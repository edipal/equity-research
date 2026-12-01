#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage report DOCX for
British American Tobacco p.l.c. (NYSE: BTI / LSE: BATS.L) from verified Task 1–4 deliverables:
  - research/companies/BTI/models/BTI_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/BTI/reports/BTI_Research_Document_2026-11-30.md
  - research/companies/BTI/reports/BTI_Valuation_Analysis_2026-11-30.md
  - research/companies/BTI/thesis.md
  - research/companies/BTI/reports/charts/*.png (22 charts @ 300 DPI)

Output:
  - research/companies/BTI/reports/BTI_Initiation_Report_2026-11-30.docx
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, List, Optional, Sequence

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/BTI")
MODEL_PATH = BASE / "models/BTI_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE / "reports/BTI_Research_Document_2026-11-30.md"
VALUATION_MD = BASE / "reports/BTI_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE / "thesis.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/BTI_Initiation_Report_2026-11-30.docx"
SNAP_PATH = BASE / "data/model_snapshot.json"

# Color palette (institutional equity research)
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_LIGHT_BG = "EEF4FA"
HEX_ZEBRA = "F7FAFC"
HEX_AMBER_BG = "FFF4E5"
HEX_AMBER_BORDER = "B45309"
HEX_GREEN_BG = "E8F5E9"
HEX_GREEN_TEXT = "1B5E20"
HEX_BORDER = "CBD5E1"
HEX_MUTED = "595959"
HEX_DARK = "1E293B"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_AMBER = RGBColor(0x92, 0x40, 0x0E)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"

# Load verified Excel workbook (data_only=True) & snapshot
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
base_s = snap["base"]
bear_s = snap["bear"]
bull_s = snap["bull"]


# ── XML Helpers ──────────────────────────────────────────────────────────────
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), spec.get("val", "single"))
        el.set(qn("w:sz"), str(spec.get("sz", 4)))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), spec.get("color", HEX_BORDER))
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(table, color: str = HEX_BORDER, sz: int = 4) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz+2}" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz+2}" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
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


def add_p_bottom_border(paragraph, color_hex: str = HEX_NAVY, sz: int = 8) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


# ── Inline Markdown Tokenizer (ZERO raw **, *, ` left in DOCX!) ──────────────
INLINE_RE = re.compile(
    r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*|\[([^\]]+)\]\((https?://[^)]+)\))"
)


def strip_md_plain(text: str) -> str:
    """Strip inline markdown syntax cleanly to plain text (used in table cells)."""
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("**", "").replace("`", "")
    # Remove paired single asterisks used for italics while preserving stray * footnotes if any
    text = re.sub(r"(?<!\*)\*([^*\n]+)\*(?!\*)", r"\1", text)
    return text.strip()


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color: RGBColor = RGB_DARK, base_bold: bool = False) -> None:
    """Render inline markdown (**bold**, *italic*, `code`, [label](url)) as native Word runs."""
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos : m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
        elif tok.startswith("`") and tok.endswith("`"):
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = RGB_NAVY
            r.bold = base_bold
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = True
            r.bold = base_bold
        elif tok.startswith("["):
            lbl, url = m.group(2), m.group(3)
            add_hyperlink(paragraph, lbl, url)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = base_bold


# ── Formatting Helpers ───────────────────────────────────────────────────────
def fmt_num(v: Any, dec: int = 0, prefix: str = "", suffix: str = "") -> str:
    if v is None or v == "—" or v == "":
        return "—"
    if isinstance(v, str):
        return v
    try:
        fv = float(v)
        if abs(fv) < 1e-9:
            fv = 0.0
        if dec == 0:
            s = f"{fv:,.0f}"
        else:
            s = f"{fv:,.{dec}f}"
        if fv < 0 and prefix:
            return f"-{prefix}{s[1:]}{suffix}"
        return f"{prefix}{s}{suffix}"
    except Exception:
        return str(v)


def fmt_pct(v: Any, dec: int = 1, signed: bool = False) -> str:
    if v is None or v == "—" or v == "":
        return "—"
    if isinstance(v, str):
        return v
    fv = float(v) * 100.0
    if signed:
        return f"{fv:+.{dec}f}%"
    return f"{fv:.{dec}f}%"


def fmt_mult(v: Any, dec: int = 1) -> str:
    if v is None or v == "—" or v == "":
        return "—"
    if isinstance(v, str):
        return v
    return f"{float(v):.{dec}f}x"


# ── Document Styling Builders ────────────────────────────────────────────────
def add_section_heading(doc: Document, text: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    add_p_bottom_border(p, HEX_NAVY, sz=10)


def add_sub_heading(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE


def add_sub_sub_heading(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_rich_runs(p, text, base_size=size, base_color=RGB_DARK)


def add_bullet_p(doc: Document, text: str, bullet: str = "•", space_after: float = 3.0, size: float = 9.3, indent: float = 0.22) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size, base_color=RGB_DARK)


def add_callout_box(doc: Document, title: str, body: str, fill_hex: str = HEX_LIGHT_BG, border_hex: str = HEX_NAVY) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=80, bottom=80, left=130, right=120)
    set_cell_borders(
        cell,
        top={"val": "single", "sz": 4, "color": border_hex},
        bottom={"val": "single", "sz": 4, "color": border_hex},
        left={"val": "single", "sz": 24, "color": border_hex},
        right={"val": "single", "sz": 4, "color": border_hex},
    )
    set_row_cant_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r_t = p.add_run(title + "  ")
    r_t.font.name = "Calibri"
    r_t.font.size = Pt(9.5)
    r_t.font.bold = True
    r_t.font.color.rgb = RGB_NAVY
    add_rich_runs(p, body, base_size=9.2, base_color=RGB_DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_styled_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[float]] = None,
    right_align_from: int = 1,
    bold_rows: Optional[set[int]] = None,
    highlight_rows: Optional[dict[int, str]] = None,
    font_size: float = 8.0,
    title: Optional[str] = None,
    source: Optional[str] = None,
    cell_pad_v: int = 42,
) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = RGB_NAVY

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    if col_widths is None:
        total_w = 6.9
        first_w = min(2.4, max(1.6, total_w * 0.34))
        rem_w = (total_w - first_w) / max(1, ncols - 1)
        col_widths = [first_w] + [rem_w] * (ncols - 1)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for c_idx, h_txt in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        cell.width = Inches(col_widths[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=max(26, cell_pad_v + 10), bottom=max(26, cell_pad_v + 10), left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_plain(str(h_txt)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or {}

    for r_idx, row_vals in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        set_row_cant_split(row)
        is_bold = r_idx in bold_rows
        bg = highlight_rows.get(r_idx)
        if bg is None:
            if is_bold:
                bg = HEX_LIGHT_BG
            elif r_idx % 2 == 1:
                bg = HEX_ZEBRA
        for c_idx in range(ncols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.width = Inches(col_widths[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(strip_md_plain(str(val)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or (c_idx == 0 and str(val).startswith("TOTAL"))
            r.font.color.rgb = RGB_NAVY if is_bold else RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.9) -> None:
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
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(1)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = RGB_MUTED


# ── Markdown Block Renderer (Zero Raw Markdown Leakage) ──────────────────────
def render_markdown_lines(doc: Document, lines: Sequence[str], chart_hooks: Optional[dict[str, tuple[str, str, str]]] = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, numbered lists, and tables to native Word."""
    chart_hooks = chart_hooks or {}
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].rstrip("\n")
        s = line.strip()
        if not s or s == "---":
            i += 1
            continue

        # Markdown table block
        if s.startswith("|") and s.endswith("|"):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                data_rows = []
                for tl in tbl_lines[1:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    # Skip separator row |---|---|
                    if all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in cells if c):
                        continue
                    data_rows.append(cells)
                if data_rows:
                    ncols = len(headers)
                    total_w = 6.9
                    if ncols == 2:
                        cws = [2.1, 4.8]
                    elif ncols == 3:
                        cws = [1.8, 1.5, 3.6]
                    elif ncols == 4:
                        cws = [1.7, 1.1, 1.1, 3.0]
                    elif ncols == 5:
                        cws = [1.6, 1.1, 1.1, 1.1, 2.0]
                    else:
                        first_w = min(2.0, total_w * 0.28)
                        cws = [first_w] + [(total_w - first_w) / (ncols - 1)] * (ncols - 1)
                    # Determine numeric alignment (only right-align if cols look mostly numeric)
                    add_styled_table(
                        doc,
                        headers=headers,
                        rows=data_rows,
                        col_widths=cws,
                        right_align_from=99,  # text tables left-aligned cleanly
                        font_size=7.9,
                    )
            continue

        # Headings
        if s.startswith("### "):
            htxt = strip_md_plain(s[4:])
            add_sub_sub_heading(doc, htxt)
            i += 1
            continue
        if s.startswith("## "):
            htxt = strip_md_plain(s[3:])
            add_sub_heading(doc, htxt)
            i += 1
            if htxt in chart_hooks:
                fn, cap, src = chart_hooks[htxt]
                add_chart(doc, fn, cap, src)
            continue

        # Blockquote -> callout
        if s.startswith("> "):
            q_lines = []
            while i < n and lines[i].strip().startswith(">"):
                q_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            q_txt = " ".join(q_lines)
            add_callout_box(doc, "Key Note:", q_txt)
            continue

        # Bullet list
        if s.startswith("- ") or s.startswith("* "):
            add_bullet_p(doc, s[2:].strip(), bullet="•")
            i += 1
            continue

        # Numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet=f"{m_num.group(1)}.", indent=0.26)
            i += 1
            continue

        # Normal paragraph
        add_body_p(doc, s)
        i += 1
        # Optional chart hook keyed by substring match
        for hook_key, (fn, cap, src) in list(chart_hooks.items()):
            if hook_key.startswith("AFTER:") and hook_key[6:] in s:
                add_chart(doc, fn, cap, src)
                chart_hooks.pop(hook_key, None)


# ── Excel Extraction Helpers ─────────────────────────────────────────────────
def ws_row_vals(ws_name: str, row_idx: int, cols: Sequence[int]) -> List[Any]:
    ws = wb[ws_name]
    return [ws.cell(row_idx, c).value for c in cols]


def build_excel_table_rows(ws_name: str, row_specs: Sequence[tuple[int, str, str]], cols: Sequence[int]) -> tuple[List[List[str]], set[int]]:
    """row_specs: list of (excel_row, label_override_or_empty, fmt_type)"""
    ws = wb[ws_name]
    out_rows: List[List[str]] = []
    bold_set: set[int] = set()
    for idx, (r_num, lbl, fmt) in enumerate(row_specs):
        label = lbl if lbl else str(ws.cell(r_num, 1).value or "")
        is_bold = fmt.endswith(":B")
        base_fmt = fmt[:-2] if is_bold else fmt
        if is_bold:
            bold_set.add(idx)
        vals = [ws.cell(r_num, c).value for c in cols]
        formatted = [label]
        for v in vals:
            if base_fmt == "gbp0":
                formatted.append(fmt_num(v, 0, "£"))
            elif base_fmt == "num0":
                formatted.append(fmt_num(v, 0))
            elif base_fmt == "gbp2":
                formatted.append(fmt_num(v, 2, "£"))
            elif base_fmt == "usd2":
                formatted.append(fmt_num(v, 2, "$"))
            elif base_fmt == "pct1":
                formatted.append(fmt_pct(v, 1))
            elif base_fmt == "pct1s":
                formatted.append(fmt_pct(v, 1, signed=True))
            elif base_fmt == "mult2":
                formatted.append(fmt_mult(v, 2))
            elif base_fmt == "mult1":
                formatted.append(fmt_mult(v, 1))
            elif base_fmt == "dec1":
                formatted.append(fmt_num(v, 1))
            else:
                formatted.append(str(v) if v is not None else "—")
        out_rows.append(formatted)
    return out_rows, bold_set


# ── Main Assembly ────────────────────────────────────────────────────────────
def assemble_report() -> None:
    doc = Document()

    # Configure page setup (US Letter, clean 0.75" top/bottom, 0.8" left/right -> 6.9" text width)
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.68)
    section.bottom_margin = Inches(0.68)
    section.left_margin = Inches(0.80)
    section.right_margin = Inches(0.80)
    section.header_distance = Inches(0.32)
    section.footer_distance = Inches(0.32)
    section.different_first_page_header_footer = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Running Header (pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("BRITISH AMERICAN TOBACCO P.L.C. (NYSE: BTI / LSE: BATS.L)  |  INITIATING COVERAGE  |  2026-11-30")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.8)
    hr.font.color.rgb = RGB_MUTED
    add_p_bottom_border(hp, HEX_BORDER, sz=4)

    # Running Footer (both first page AND subsequent pages)
    for ftr in (section.first_page_footer, section.footer):
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run(f"{DRAFT_BANNER}    |    Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.5)
        r1.font.bold = True
        r1.font.color.rgb = RGB_MUTED
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = RGB_MUTED
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.5)
        r2.font.color.rgb = RGB_MUTED
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.5)
        r_np.font.color.rgb = RGB_MUTED
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1 — INITIATING COVERAGE FRONT SHEET (Written from Locked Excel Data)
    # =========================================================================
    # Top Draft Compliance Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    b_cell = b_tbl.cell(0, 0)
    b_cell.width = Inches(6.9)
    set_cell_shading(b_cell, HEX_AMBER_BG)
    set_cell_margins(b_cell, top=45, bottom=45, left=90, right=90)
    set_cell_borders(
        b_cell,
        top={"val": "single", "sz": 8, "color": HEX_AMBER_BORDER},
        bottom={"val": "single", "sz": 8, "color": HEX_AMBER_BORDER},
        left={"val": "single", "sz": 8, "color": HEX_AMBER_BORDER},
        right={"val": "single", "sz": 8, "color": HEX_AMBER_BORDER},
    )
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run(DRAFT_BANNER)
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGB_AMBER

    # Masthead Table (Navy Header Band)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    m_tbl.autofit = False
    mc0, mc1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    mc0.width, mc1.width = Inches(4.65), Inches(2.25)
    for c in (mc0, mc1):
        set_cell_shading(c, HEX_NAVY)
        set_cell_margins(c, top=75, bottom=75, left=110, right=110)
    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_before = Pt(0)
    mp0.paragraph_format.space_after = Pt(1)
    r_ic = mp0.add_run("INITIATING COVERAGE  |  GLOBAL CONSUMER STAPLES & NICOTINE\n")
    r_ic.font.name = "Calibri"
    r_ic.font.size = Pt(8.5)
    r_ic.font.bold = True
    r_ic.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)
    r_co = mp0.add_run("British American Tobacco p.l.c.")
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(16.5)
    r_co.font.bold = True
    r_co.font.color.rgb = RGB_WHITE
    mp0b = mc0.add_paragraph()
    mp0b.paragraph_format.space_before = Pt(1)
    mp0b.paragraph_format.space_after = Pt(0)
    r_tk = mp0b.add_run("NYSE: BTI (1:1 USD ADR)  |  LSE: BATS.L (GBP)  |  SEC CIK: 0001303523")
    r_tk.font.name = "Calibri"
    r_tk.font.size = Pt(8.5)
    r_tk.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_before = Pt(0)
    mp1.paragraph_format.space_after = Pt(0)
    r_dt = mp1.add_run("Report Date: November 30, 2026\n")
    r_dt.font.name = "Calibri"
    r_dt.font.size = Pt(8.5)
    r_dt.font.bold = True
    r_dt.font.color.rgb = RGB_WHITE
    r_mc = mp1.add_run("Market Close: November 27, 2026\nAccounting: IFRS (GBP £M)\n[ANALYST NAME — REVIEW REQUIRED]")
    r_mc.font.name = "Calibri"
    r_mc.font.size = Pt(7.8)
    r_mc.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # Pull live headline valuation metrics from Valuation Summary tab
    vs_ws = wb["Valuation Summary"]
    bti_px = float(vs_ws["B7"].value)
    bats_px = float(vs_ws["C7"].value)
    tgt_usd = float(vs_ws["B9"].value)
    tgt_gbp = float(vs_ws["C9"].value)
    upside_usd = float(vs_ws["B10"].value)
    div_yld = float(vs_ws["B11"].value)
    tsr_usd = float(vs_ws["B12"].value)

    # Rating & Market Data Box (2-column split)
    rb_tbl = doc.add_table(rows=1, cols=2)
    rb_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    rb_tbl.autofit = False
    rc0, rc1 = rb_tbl.cell(0, 0), rb_tbl.cell(0, 1)
    rc0.width, rc1.width = Inches(2.55), Inches(4.35)
    set_cell_shading(rc0, HEX_GREEN_BG)
    set_cell_shading(rc1, HEX_LIGHT_BG)
    set_cell_margins(rc0, top=65, bottom=65, left=100, right=90)
    set_cell_margins(rc1, top=55, bottom=55, left=95, right=90)
    for c in (rc0, rc1):
        set_cell_borders(
            c,
            top={"val": "single", "sz": 6, "color": HEX_NAVY},
            bottom={"val": "single", "sz": 6, "color": HEX_NAVY},
            left={"val": "single", "sz": 6, "color": HEX_NAVY},
            right={"val": "single", "sz": 6, "color": HEX_NAVY},
        )
    rp0 = rc0.paragraphs[0]
    rp0.paragraph_format.space_before = Pt(0)
    rp0.paragraph_format.space_after = Pt(1)
    r_lbl = rp0.add_run("RATING:  ")
    r_lbl.font.name = "Calibri"
    r_lbl.font.size = Pt(10)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = RGB_DARK
    r_buy = rp0.add_run("BUY\n")
    r_buy.font.name = "Calibri"
    r_buy.font.size = Pt(15)
    r_buy.font.bold = True
    r_buy.font.color.rgb = RGB_GREEN

    r_pt = rp0.add_run(f"12M Target: ${tgt_usd:.2f} / £{tgt_gbp:.2f}\n")
    r_pt.font.name = "Calibri"
    r_pt.font.size = Pt(10.5)
    r_pt.font.bold = True
    r_pt.font.color.rgb = RGB_NAVY

    r_up = rp0.add_run(
        f"Price Upside: {upside_usd*100:+.1f}%  |  Div Yield: {div_yld*100:.2f}%\n"
        f"Implied 12M Total Return: {tsr_usd*100:+.1f}%\n"
        f"Bear $54.00 | Base $73.00 | Bull $90.00"
    )
    r_up.font.name = "Calibri"
    r_up.font.size = Pt(8.2)
    r_up.font.bold = True
    r_up.font.color.rgb = RGB_DARK

    rp1 = rc1.paragraphs[0]
    rp1.paragraph_format.space_before = Pt(0)
    rp1.paragraph_format.space_after = Pt(0)
    rp1.paragraph_format.line_spacing = 1.15
    snap_lines = [
        ("Current Price: ", f"NYSE: BTI ${bti_px:.2f} (1:1 ADR)  |  LSE: BATS.L £{bats_px:.2f} (4,599p)"),
        ("52-Week Range: ", "$52.06 – $67.30 (BTI)  |  £37.94 – £53.68 (BATS.L)  |  GBP/USD: 1.3107"),
        ("Market Cap / Diluted Shares: ", "$130.8B (£99.8B)  |  2,165.0M Diluted Shares (Nov 2026)"),
        ("Standalone Operating EV: ", "$167.9B (£128.1B)  |  Excludes £6.33B Net ITC + Hotels Stake"),
        ("Valuation Multiples: ", "10.4x LTM Adj. EBITDA  |  11.6x FY27E Adj. P/E  |  8.07% GBP WACC"),
    ]
    for idx_s, (k, v) in enumerate(snap_lines):
        rk = rp1.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.1)
        rk.font.bold = True
        rk.font.color.rgb = RGB_NAVY
        rv = rp1.add_run(v + ("\n" if idx_s < len(snap_lines) - 1 else ""))
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.1)
        rv.font.color.rgb = RGB_DARK

    # Headline Thesis Title & 4 Quantified Bullets
    ht_p = doc.add_paragraph()
    ht_p.paragraph_format.space_before = Pt(4)
    ht_p.paragraph_format.space_after = Pt(2)
    r_ht = ht_p.add_run("Initiating at BUY ($73.00 / £55.69): Velo Plus Breakout & Cash-Return Flywheel Priced at a Deep Discount")
    r_ht.font.name = "Calibri"
    r_ht.font.size = Pt(10.0)
    r_ht.font.bold = True
    r_ht.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Velo Plus Ignites U.S. Modern Oral Inflection:** H1 2026 Modern Oral revenue surged +41.1% YoY (+48% cc) as Velo Plus scaled to >20% U.S. pouch volume share, driving New Categories from £3.62B (FY25A) to £6.88B by FY30E (+13.7% CAGR) with Category Contribution margin expanding from 11.7% to 22.0% [ASSUMPTION].",
        "**U.S. Combustibles Stabilization & Illicit Vape Enforcement:** U.S. revenue returned to growth (+3.7% cc in H1 2026) on +6%–7% combustibles pricing power and accelerating federal/state enforcement against illicit disposable vapes (14+ state registries enacted, FDA/DOJ task force), supporting legitimate Vuse recovery.",
        "**~6.7% Shareholder Yield & Organic Deleveraging:** BAT generates £7.39B–£9.76B in annual Levered FCF Before Dividends across FY26E–FY30E (1.36x–1.68x dividend coverage; £9.34B–£11.44B CFO less PP&E CapEx), funding a 5.45% cash dividend (£2.51/sh FY26E) plus £1.3B–£1.8B/yr buybacks while reducing Net Debt/EBITDA from 2.65x to 1.59x.",
        "**Deep Valuation Discount Plus £6.33B ITC SOTP Floor:** At $60.40 (£45.99), BAT trades at 10.4x LTM Adj. EBITDA and 11.6x FY27E P/E (36% EV/EBITDA discount to PM at 16.2x), while our 50% DCF Perpetuity ($76.44) / 25% DCF Exit ($66.41) / 25% Comps ($72.64) blend yields $73.00 (£55.69), including £6.33B ($3.83/ADR) net ITC + Hotels value.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet="■", space_after=1.4, size=7.8, indent=0.16)

    # Page 1 Figure 1 (compact 3.55" width so entire front sheet + 9-row table fits cleanly on Page 1!)
    fig1_p = doc.add_paragraph()
    fig1_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fig1_p.paragraph_format.space_before = Pt(1)
    fig1_p.paragraph_format.space_after = Pt(1)
    fig1_p.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))

    # Page 1 Compact Financial Summary Table (FY2023A–FY2028E, single-line labels, compact padding)
    p1_cols = [3, 4, 5, 7, 8, 9]
    p1_hdrs = ["Summary (£M / £)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    is_ws = wb["Income Statement"]
    cf_ws = wb["Cash Flow Statement"]
    bs_ws = wb["Balance Sheet"]
    rm_ws = wb["Revenue Model"]
    p1_rows = [
        ["Net Revenue (£M)"] + [fmt_num(is_ws.cell(6, c).value, 0, "£") for c in p1_cols],
        ["New Categories (£M)"] + [fmt_num(rm_ws.cell(14, c).value, 0, "£") for c in p1_cols],
        ["APFO (£M)"] + [fmt_num(is_ws.cell(41, c).value, 0, "£") for c in p1_cols],
        ["APFO Margin (%)"] + [fmt_pct(is_ws.cell(42, c).value, 1) for c in p1_cols],
        ["Adj. EBITDA (£M)"] + [fmt_num(is_ws.cell(43, c).value, 0, "£") for c in p1_cols],
        ["Adj. Diluted EPS (£)"] + [fmt_num(is_ws.cell(47, c).value, 2, "£") for c in p1_cols],
        ["Dividend / Share (£)"] + [fmt_num(is_ws.cell(49, c).value, 2, "£") for c in p1_cols],
        ["Levered FCF (£M)"] + [fmt_num(cf_ws.cell(49, c).value, 0, "£") for c in p1_cols],
        ["Net Debt / EBITDA"] + [fmt_mult(bs_ws.cell(47, c).value, 2) for c in p1_cols],
    ]
    add_styled_table(
        doc,
        headers=p1_hdrs,
        rows=p1_rows,
        col_widths=[1.80, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
        right_align_from=1,
        bold_rows={0, 2, 5, 7},
        font_size=7.3,
        cell_pad_v=14,
        source="FY2025 Form 20-F (2026-02-13), H1 2026 Form 6-K (2026-07-30), Analyst Model (FY26E–FY28E [ASSUMPTION]).",
    )

    # =========================================================================
    # PAGE 2 — TABLE OF CONTENTS
    # =========================================================================
    add_section_heading(doc, "TABLE OF CONTENTS", page_break=True)
    toc_note = doc.add_paragraph()
    toc_note.paragraph_format.space_after = Pt(6)
    rn = toc_note.add_run("Automatic Word Table of Contents (refreshed on LibreOffice PDF export):")
    rn.font.name = "Calibri"
    rn.font.size = Pt(8.5)
    rn.font.italic = True
    rn.font.color.rgb = RGB_MUTED

    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')

    # Clean Report Navigation Overview Table on Page 2
    nav_rows = [
        ["Page 1", "Initiating Coverage Front Sheet", "Rating (BUY), $73.00 / £55.69 Target, Key Bullets, Figure 1, Summary Financials"],
        ["Section 1", "Investment Thesis, Pillars, Risks & Catalysts", "5 Quantified Thesis Pillars, 12 Categorized Risks, Stop-Loss Triggers & Catalyst Calendar"],
        ["Section 2", "Company 101: Business, Products, Industry & Moat", "Overview, History, Leadership, Brand Portfolio, Regulatory Landscape, Competition & TAM"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "Historical Performance, Category & Regional Projections, Margin Bridges, FCF & Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis & Target Price Derivation", "GBP Gross-Cap WACC, Standalone DCF, ITC SOTP Bridge, 5×5 Sensitivities, Global Comps & Football Field"],
        ["Appendix A", "Extended Financial Model Tables (FY23A–FY30E)", "Full 9-Period Income Statement, Cash Flow Statement, Balance Sheet & Revenue Breakdown"],
        ["Appendix B", "Data Sources & References", "12 Dated Primary SEC Filings, Press Releases & Market Data Sources (Clickable Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Draft Compliance Notice, Not Investment Advice, GAAP/Non-GAAP Notes & Review Sign-Off"],
    ]
    add_styled_table(
        doc,
        headers=["Section", "Report Module", "Key Contents & Deliverables"],
        rows=nav_rows,
        col_widths=[1.0, 2.35, 3.55],
        right_align_from=99,
        font_size=8.2,
        title="Initiating Coverage Report Roadmap",
    )

    # =========================================================================
    # SECTION 1 — INVESTMENT THESIS, KEY RISKS & CATALYSTS
    # =========================================================================
    add_section_heading(doc, "1. INVESTMENT THESIS, KEY RISKS & CATALYSTS", page_break=True)
    thesis_lines = THESIS_MD.read_text(encoding="utf-8").splitlines()
    # Extract everything after header metadata (starting at ## 1. CORE INVESTMENT THESIS)
    t_start = next((idx for idx, l in enumerate(thesis_lines) if l.startswith("## 1. CORE INVESTMENT THESIS")), 15)
    # Stop before chronological update log (keep core thesis, pillars, risks/triggers, catalysts)
    t_end = next((idx for idx, l in enumerate(thesis_lines) if l.startswith("## 5. CHRONOLOGICAL")), len(thesis_lines))
    render_markdown_lines(doc, thesis_lines[t_start:t_end])

    add_callout_box(
        doc,
        "Asymmetric Risk/Reward Summary:",
        "Our scenario framework assigns a 20% Bear ($54.00 / -10.6% price), 60% Base ($73.00 / +20.9% price), and 20% Bull ($90.00 / +49.0% price) probability distribution, yielding a probability-weighted expected value of $72.51 (£55.32) — a ~4.6-to-1 upside-to-downside price ratio before factoring in BAT's 5.45% annual cash dividend yield.",
    )

    # =========================================================================
    # SECTION 2 — COMPANY 101 (Verbatim Conversion of Task 1 Research Document)
    # =========================================================================
    add_section_heading(doc, "2. COMPANY 101: BRITISH AMERICAN TOBACCO P.L.C.", page_break=True)
    res_lines = RESEARCH_MD.read_text(encoding="utf-8").splitlines()
    r_start = next((idx for idx, l in enumerate(res_lines) if l.startswith("## 1. COMPANY OVERVIEW")), 25)
    r_end = next((idx for idx, l in enumerate(res_lines) if l.startswith("## 10. DATA SOURCES")), len(res_lines))

    # Inline chart hooks embedded directly in Company 101 where each topic is discussed
    company101_hooks = {
        "1. COMPANY OVERVIEW": (
            "chart_04_revenue_by_geography_stacked_bar.png",
            "Figure 4 — Revenue by Geographic Segment Stacked Bar (FY2023A–FY2030E)",
            "FY2025 Form 20-F Note 2 p.115, H1 2026 Form 6-K p.24, Analyst Model [ASSUMPTION].",
        ),
        "AFTER:ITC Hotels": (
            "chart_17_itc_limited_sotp_bridge.png",
            "Figure 16 — ITC Limited Mark-to-Market & ITC Hotels Cash Exit Bridge (£M)",
            "FY2025 20-F, H1 2026 6-K, BAT ITC Hotels RNS (2026-11-30), yfinance (2026-11-27).",
        ),
        "4. PRODUCTS & SERVICES": (
            "chart_03_revenue_by_product_stacked_area.png",
            "Figure 3 — Revenue by Product Category Stacked Area (FY2023A–FY2030E)",
            "FY2025 Form 20-F Note 2, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
        ),
        "AFTER:Velo Plus has transformed BAT": (
            "chart_06_velo_plus_modern_oral_explosion.png",
            "Figure 6 — Modern Oral (Velo / Velo Plus) Revenue Trajectory & U.S. Volume Share",
            "FY2025 Form 20-F, H1 2026 Form 6-K, 2026 CMD Form 6-K, Analyst Model [ASSUMPTION].",
        ),
        "6. INDUSTRY OVERVIEW": (
            "chart_07_combustibles_volume_vs_pricing.png",
            "Figure 7 — Combustibles Cigarette Volume Contraction vs. Realized Price/Mix Resilience",
            "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
        ),
        "7. COMPETITIVE LANDSCAPE": (
            "chart_16_regional_apfo_profit_pool.png",
            "Figure 15 — Regional Revenue & Adjusted Profit from Operations (APFO) Profit Pool",
            "FY2025 Form 20-F Note 2 p.115, H1 2026 Form 6-K p.24.",
        ),
        "8. MARKET OPPORTUNITY (TAM & HORIZON 2030)": (
            "chart_05_new_categories_growth_mix.png",
            "Figure 5 — New Categories Revenue Mix & Smokeless Share of Group Revenue",
            "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
        ),
    }
    render_markdown_lines(doc, res_lines[r_start:r_end], chart_hooks=company101_hooks)

    # =========================================================================
    # SECTION 3 — FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", page_break=True)

    add_sub_heading(doc, "3.1 Historical Performance & Revenue Inflection (FY2023A–LTM H1 2026A)")
    add_body_p(
        doc,
        "British American Tobacco's reported IFRS revenue declined from **£27,283M** in FY2023A to **£25,867M** in FY2024A (-5.2% YoY) and **£25,610M** in FY2025A (-1.0% YoY), weighed down by the September 2023 Russia/Belarus divestment, adverse translational FX (stronger GBP), Bangladesh/Australia excise shocks, and illicit disposable vape cannibalization in the United States. Crucially, however, **H1 2026 marked an operational inflection point**: reported revenue rose +1.4% YoY (+4.3% constant currency) to £12,235M, lifting **LTM H1 2026A revenue to £25,776M** (+0.6% vs. FY2025A), led by U.S. regional growth (+3.7% cc) and explosive Modern Oral expansion (+41.1% reported / +48% cc to £580M in H1 2026 alone)."
    )
    add_chart(
        doc,
        "chart_02_revenue_and_growth.png",
        "Figure 2 — Consolidated Net Revenue (£B) & YoY Growth Trajectory (FY2023A–FY2030E)",
        "FY2025 Form 20-F (2026-02-13), H1 2026 Form 6-K (2026-07-30), Analyst Model [ASSUMPTION].",
    )

    # Revenue by Product & Geography Table (FY23A, FY24A, FY25A, LTM H1 26A, FY26E–FY30E -> show 8 annual cols cleanly, LTM in Appendix A)
    ann_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    ann_hdrs = ["Revenue Model (£M, IFRS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows, rev_bold = build_excel_table_rows(
        "Revenue Model",
        [
            (6, "Combustibles (Cigarettes & RYO)", "num0"),
            (8, "Modern Oral (Velo / Velo Plus)", "num0"),
            (10, "Vapour (Vuse / Vuse Ultra)", "num0"),
            (12, "Heated Products (glo / glo Hilo)", "num0"),
            (14, "Total New Categories", "num0:B"),
            (16, "Traditional Oral (Grizzly / Snus)", "num0"),
            (18, "Total Smokeless Revenue", "num0:B"),
            (19, "  Smokeless % of Group Revenue", "pct1"),
            (20, "Other Revenue", "num0"),
            (21, "TOTAL GROUP REVENUE", "gbp0:B"),
            (22, "  Total Revenue YoY Growth %", "pct1s"),
            (26, "United States (Reynolds American)", "num0"),
            (28, "Americas & Europe (AME)", "num0"),
            (30, "Asia-Pacific, ME & Africa (APMEA)", "num0"),
            (38, "New Categories Contribution (£M)", "num0:B"),
            (39, "  New Categories Contribution Margin %", "pct1"),
        ],
        ann_cols,
    )
    add_styled_table(
        doc,
        headers=ann_hdrs,
        rows=rev_rows,
        col_widths=[2.10] + [0.60] * 8,
        right_align_from=1,
        bold_rows=rev_bold,
        font_size=7.3,
        title="Table 1 — Revenue by Product Category, Geographic Segment & New Categories Profitability (£M)",
        source="FY2025 Form 20-F Note 2, H1 2026 Form 6-K, Analyst Model Revenue Model Tab (FY26E–FY30E [ASSUMPTION]).",
    )

    add_sub_heading(doc, "3.2 Profitability, Margin Architecture & IFRS vs. Non-GAAP Reconciliation")
    add_body_p(
        doc,
        "A rigorous analysis of BAT requires separating **IFRS Reported Operating Profit** from **Adjusted Profit from Operations (APFO)** — while never obscuring real cash outflows. In FY2023A, BAT recorded a £27.6B non-cash impairment on U.S. acquired combustible trademarks (Reynolds American), resulting in an IFRS operating loss of -£15,751M despite underlying APFO of £12,465M (45.7% margin). In FY2024A, BAT took a £6,204M Canada CCAA litigation settlement charge, reducing IFRS EBIT to £2,736M vs. £11,890M APFO (46.0% margin). In FY2025A, clean IFRS EBIT rebounded sharply to £9,984M (39.0% margin) against £11,572M APFO (45.2% margin), with the £1,588M bridge consisting primarily of acquired trademark amortization (~£1,036M, non-cash), Fit2Win restructuring, and ongoing ITCAN CCAA accounting adjustments."
    )
    add_body_p(
        doc,
        "**Critical Earnings Quality Discipline:** Throughout our model and DCF, **Stock-Based Compensation (£113M in FY2025A, growing to £134M by FY2030E) is strictly expensed inside Employee Benefit Costs, APFO, Adjusted EBITDA, and Standalone DCF UFCF** — we never add back SBC. Furthermore, New Categories Category Contribution inflected from barely breakeven (£17M, 0.5% margin in FY2023A) to £425M (11.7% margin) in FY2025A, and we project it reaches **£1,514M (22.0% margin) by FY2030E** [ASSUMPTION], driving consolidated APFO margin expansion from **45.2% (FY25A) to 47.8% (FY30E)**."
    )
    add_chart(
        doc,
        "chart_08_new_categories_contribution_margin.png",
        "Figure 8 — New Categories Contribution (£M) & Margin Inflection (FY2023A–FY2030E)",
        "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_10_gross_and_operating_margins.png",
        "Figure 9 — Consolidated Gross Contribution, Adjusted EBITDA & APFO Margin Progression",
        "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_11_apfo_vs_ifrs_ebit_bridge.png",
        "Figure 10 — IFRS Reported Operating Profit vs. Adjusted Profit from Operations (APFO) Bridge",
        "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
    )

    # Income Statement Summary Table
    is_rows, is_bold = build_excel_table_rows(
        "Income Statement",
        [
            (6, "Net Revenue", "gbp0:B"),
            (9, "Gross Contribution (Rev Less Raw Mat.)", "num0"),
            (10, "  Gross Contribution Margin %", "pct1"),
            (11, "Employee Benefit Costs (incl. SBC)", "num0"),
            (12, "  Memo: Stock-Based Comp (Expensed)", "num0"),
            (13, "Operational D&A", "num0"),
            (20, "Operating Profit / (Loss) — IFRS EBIT", "num0:B"),
            (24, "Net Finance Costs", "num0"),
            (25, "Share of Post-Tax Associates (ITC)", "num0"),
            (29, "Net Income (IFRS Reported)", "num0:B"),
            (37, "Diluted EPS (IFRS Reported, £/sh)", "gbp2"),
            (41, "Adjusted Profit from Operations (APFO)", "gbp0:B"),
            (42, "  APFO Margin %", "pct1"),
            (43, "Adjusted EBITDA (SBC Expensed)", "gbp0:B"),
            (47, "Adjusted Diluted EPS (£ / share)", "gbp2:B"),
            (49, "Dividend Declared per Share (£ / sh)", "gbp2"),
        ],
        ann_cols,
    )
    add_styled_table(
        doc,
        headers=["Income Statement & Non-GAAP (£M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        rows=is_rows,
        col_widths=[2.10] + [0.60] * 8,
        right_align_from=1,
        bold_rows=is_bold,
        font_size=7.3,
        title="Table 2 — Consolidated Income Statement & Non-GAAP APFO / EBITDA Reconciliation (£M)",
        source="FY2025 Form 20-F p.214, H1 2026 Form 6-K, Analyst Model Income Statement Tab [ASSUMPTION].",
    )

    add_sub_heading(doc, "3.3 Cash Flow Generation, Dividend Coverage, Deleveraging & Capital Allocation")
    add_body_p(
        doc,
        "Cash conversion is BAT's defining institutional franchise attribute. In FY2023A and FY2024A, BAT generated **£10,714M** and **£10,125M** in IFRS operating cash flow; FY2025A CFO stepped down temporarily to **£6,342M** due to the one-off upfront Canada CCAA settlement deposit, before rebounding cleanly to **£9,941M in FY2026E and £11,991M by FY2030E** [ASSUMPTION]. Gross CapEx remains remarkably capital-light (~2.2%–2.9% of revenue; £601M–£704M historically, £749M in FY2026E moderating to £699M by FY2030E as Velo Plus capacity scales). After full gross CapEx, net cash interest, and IFRS 16 lease payments, **BAT Levered Cash Flow Before Dividends** expands from **£3,991M in FY2025A** (CCAA-trough) to **£7,392M in FY2026E and £9,762M by FY2030E** (with standard CFO less PP&E CapEx reaching **£9,343M–£11,441M**), covering the progressive ordinary dividend **1.36x to 1.68x** while funding **£1.3B–£1.8B/yr in ongoing share buybacks** (reducing diluted shares from 2,165M in FY26E to 2,043M by FY30E) and driving **Net Debt / Adjusted EBITDA cleanly down from 2.65x (H1 26A) to 2.00x (FY28E) and 1.59x (FY30E)**."
    )
    add_chart(
        doc,
        "chart_12_free_cash_flow_and_dividend_coverage.png",
        "Figure 11 — Operating Cash Flow, BAT Levered Free Cash Flow & Dividend Coverage (FY2023A–FY2030E)",
        "FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_13_capital_allocation_flywheel.png",
        "Figure 12 — Total Shareholder Returns (Dividends + Buybacks) & Share Count Reduction",
        "FY2025 Form 20-F, H1 2026 Form 6-K, BAT Buyback 6-Ks, Analyst Model [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_15_deleveraging_and_debt_maturity.png",
        "Figure 14 — Deleveraging Path (Net Debt / Adj. EBITDA) & Bond Maturity Wall Profile",
        "FY2025 Form 20-F Note 23, H1 2026 Form 6-K, Analyst Model [ASSUMPTION].",
    )

    cf_bs_rows = [
        ["Operating Cash Flow (IFRS CFO)"] + [fmt_num(cf_ws.cell(19, c).value, 0, "£") for c in ann_cols],
        ["Total Gross CapEx (PP&E + Intangibles)"] + [fmt_num(cf_ws.cell(24, c).value, 0, "£") for c in ann_cols],
        ["Free Cash Flow (CFO Less PP&E CapEx)"] + [fmt_num(cf_ws.cell(48, c).value, 0, "£") for c in ann_cols],
        ["BAT Levered FCF Before Dividends"] + [fmt_num(cf_ws.cell(49, c).value, 0, "£") for c in ann_cols],
        ["Ordinary Dividends Paid"] + [fmt_num(cf_ws.cell(37, c).value, 0, "£") for c in ann_cols],
        ["Share Buy-Backs (Cancelled)"] + [fmt_num(cf_ws.cell(34, c).value, 0, "£") for c in ann_cols],
        ["Dividend Coverage Ratio (x)"] + [fmt_mult(cf_ws.cell(51, c).value, 2) for c in ann_cols],
        ["Total Gross Debt (incl. Leases)"] + [fmt_num(bs_ws.cell(45, c).value, 0, "£") for c in ann_cols],
        ["Cash & Short-Term Investments"] + [fmt_num((bs_ws.cell(14, c).value or 0) + (bs_ws.cell(15, c).value or 0), 0, "£") for c in ann_cols],
        ["Net Debt (£M)"] + [fmt_num(bs_ws.cell(46, c).value, 0, "£") for c in ann_cols],
        ["Net Debt / Adjusted EBITDA (x)"] + [fmt_mult(bs_ws.cell(47, c).value, 2) for c in ann_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [fmt_num(bs_ws.cell(42, c).value, 2) for c in ann_cols],
    ]
    add_styled_table(
        doc,
        headers=["Cash Flow & Balance Sheet (£M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        rows=cf_bs_rows,
        col_widths=[2.10] + [0.60] * 8,
        right_align_from=1,
        bold_rows={0, 3, 9, 10},
        font_size=7.3,
        title="Table 3 — Cash Flow Conversion, Capital Allocation & Balance Sheet Deleveraging (£M)",
        source="FY2025 Form 20-F, H1 2026 Form 6-K, Analyst Model Cash Flow & Balance Sheet Tabs [ASSUMPTION].",
    )

    add_sub_heading(doc, "3.4 Projection Assumptions & Bear / Base / Bull Scenario Analysis")
    add_body_p(
        doc,
        "Our model implements a live `CHOOSE` scenario toggle (`Case 1 = Bear`, `Case 2 = Base`, `Case 3 = Bull`) verified to balance to `0.00` across every period in all three cases. Our **Base Case** is deliberately conservative relative to management's September 2026 CMD Horizon 2030 algorithm (3%–5% revenue growth, 4%–6% APFO growth, 5%–8% EPS growth): we model **+2.6% FY25A–FY30E revenue CAGR**, **+3.8% APFO CAGR**, and **+6.4% Adjusted Diluted EPS CAGR** (aided by share count reduction and declining interest expense) [ASSUMPTION]."
    )
    scen_rows = [
        ["Bear Case (Case 1)", "20%", "-0.4%", "£25,097", "£11,226", "44.7%", "1.25% / 8.5x", "$54.00 (£41.19)", "-10.6%"],
        ["Base Case (Case 2)", "60%", "+2.6%", "£29,143", "£13,937", "47.8%", "1.75% / 10.0x", "$73.00 (£55.69)", "+20.9%"],
        ["Bull Case (Case 3)", "20%", "+4.4%", "£31,735", "£15,872", "50.0%", "2.25% / 11.5x", "$90.00 (£68.37)", "+49.0%"],
        ["Prob.-Weighted Cross-Check", "100%", "+2.4%", "£28,852", "£13,782", "47.8%", "Blended", "$72.51 (£55.32)", "+20.1%"],
    ]
    add_styled_table(
        doc,
        headers=["Scenario", "Prob.", "Rev CAGR", "FY30E Rev", "FY30E APFO", "FY30E Mgn", "Term. g / Exit", "Implied Target", "vs. $60.40"],
        rows=scen_rows,
        col_widths=[1.40, 0.45, 0.62, 0.68, 0.72, 0.62, 0.85, 0.94, 0.62],
        right_align_from=1,
        bold_rows={1, 3},
        font_size=7.4,
        title="Table 4 — Bear / Base / Bull Scenario Matrix (Live Model Verified Across All 3 Cases)",
        source="Analyst Model Scenarios & Valuation Summary Tabs [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_14_bear_base_bull_scenarios.png",
        "Figure 13 — Bear / Base / Bull Consolidated Revenue & APFO Trajectories (FY2025A–FY2030E)",
        "Analyst Model Scenarios Tab (Verified BS Check = 0.00 across Bear/Base/Bull) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4 — VALUATION ANALYSIS & TARGET PRICE DERIVATION
    # =========================================================================
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH TARGET PRICE", page_break=True)

    # 4.1 WACC Build
    add_sub_heading(doc, "4.1 GBP Nominal Gross-Capitalization WACC Build (8.07%)")
    add_body_p(
        doc,
        "Because BAT reports audited IFRS financial statements in British Pounds Sterling (GBP) and trades its primary ordinary listing on the London Stock Exchange (`LSE: BATS.L`), we construct a strictly currency-matched **GBP Nominal Gross-Capitalization WACC of 8.07%** using the live UK 10-Year Gilt yield (`5.17%`), a Blume-adjusted 5-year monthly equity beta (`0.869` from raw `0.803` `BATS.L` vs. `^FTSE`), a `5.00%` UK developed-market ERP, pre-tax marginal borrowing cost of `5.50%` (`4.125%` after-tax at 25% UK statutory rate), and `5.25%` cost on BAT's £1,893M Perpetual Hybrid Bonds treated as a dedicated preferred-equity tranche."
    )
    wacc_ws = wb["WACC"]
    wacc_rows = [
        ["Risk-Free Rate (UK 10-Year Gilt Yield)", "Rf", fmt_pct(wacc_ws["C6"].value, 2), "Trading Economics UK 10Y Gilt (2026-11-30)"],
        ["Raw 5Y Monthly Beta / Blume-Adjusted Beta", "β_raw / β_adj", f"{float(wacc_ws['C7'].value):.3f} / {float(wacc_ws['C8'].value):.3f}", "yfinance 60M BATS.L vs ^FTSE; 2/3 Raw + 1/3 Mkt"],
        ["GBP Equity Risk Premium (UK Developed Market)", "ERP", fmt_pct(wacc_ws["C9"].value, 2), "Institutional UK ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Rf + β_adj × ERP)", "Ke", fmt_pct(wacc_ws["C10"].value, 2), "Equity Weight: 72.97% (£99,765M Diluted Mkt Cap)"],
        ["After-Tax Cost of Debt (5.50% × (1 - 25%))", "Kd_at", fmt_pct(wacc_ws["C16"].value, 2), "Gross Debt Weight: 25.65% (£35,063M incl. Leases)"],
        ["Cost of Perpetual Hybrid Bonds (Preferred)", "Kp", fmt_pct(wacc_ws["C17"].value, 2), "Hybrid Weight: 1.38% (£1,893M Book Carrying Value)"],
        ["GBP Nominal Gross-Cap WACC", "WACC", fmt_pct(wacc_ws["C30"].value, 2), "72.97%×9.51% + 25.65%×4.13% + 1.38%×5.25%"],
    ]
    add_styled_table(
        doc,
        headers=["WACC Component", "Symbol", "Value", "Source / Weighting Basis"],
        rows=wacc_rows,
        col_widths=[2.45, 0.85, 0.90, 2.70],
        right_align_from=2,
        bold_rows={3, 6},
        font_size=7.8,
        title="Table 5 — GBP Nominal Gross-Capitalization WACC Build",
        source="Analyst Model WACC Tab, yfinance (2026-11-27), Trading Economics UK 10Y Gilt (2026-11-30).",
    )
    add_chart(
        doc,
        "chart_26_wacc_and_capital_structure.png",
        "Figure 17 — GBP Nominal Gross-Cap WACC Build & Gross Capital Structure Weights",
        "Analyst Model WACC Tab, H1 2026 Form 6-K, yfinance (2026-11-27).",
    )

    # 4.2 Standalone DCF & ITC Non-Operating Bridge
    add_sub_heading(doc, "4.2 Standalone DCF Valuation, Non-Double-Counting Architecture & ITC SOTP Bridge")
    add_body_p(
        doc,
        "Two architectural safeguards protect the integrity of our DCF valuation against double-counting: **(1) ITC Limited (`NSE: ITC.NS`) Equity Stake:** Equity-method associate income from BAT's 22.90% stake in ITC Limited is strictly excluded from Standalone Operating EBIT and DCF UFCF; instead, we add the live mark-to-market value of BAT's 2,870.0M ITC shares (`£7,217.4M` gross at ₹304.70 & GBP/INR 121.16) net of a conservative **15% India LTCG tax & block-trade liquidity discount** (`£6,134.8M`) plus **£192.0M net cash proceeds** from BAT's November 30, 2026 complete exit of its remaining 6.3% ITC Hotels stake = **£6,326.8M (`£2.92/sh` / `$3.83/ADR`)** directly in the Enterprise-to-Equity Bridge. **(2) Canada CCAA Settlement:** Ongoing annual ITCAN net profit sweeps (`-£220M` FY26E tapering to `-£185M` FY30E) are deducted directly inside Standalone Cash Operating EBIT/UFCF; accordingly, the £2,752M balance-sheet CCAA provision is NOT also deducted as debt-like in EV."
    )

    dcf_ws = wb["DCF"]
    dcf_cols = [3, 4, 5, 6, 7]  # FY26E..FY30E
    ufcf_rows, ufcf_bold = build_excel_table_rows(
        "DCF",
        [
            (26, "Revenue (Linked from IS)", "gbp0"),
            (27, "Adjusted Profit from Operations (APFO, SBC Exp.)", "num0:B"),
            (28, "Less: Cash Restructuring Outflows (Fit2Win)", "num0"),
            (29, "Less: Canada CCAA Annual Settlement Sweep", "num0"),
            (30, "Standalone Cash Operating EBIT (Ex-ITC)", "num0:B"),
            (31, "Less: Cash Taxes on Operating EBIT (24.5%)", "num0"),
            (32, "Net Operating Profit After Tax (NOPAT)", "num0:B"),
            (33, "Plus: Operational D&A", "num0"),
            (34, "Less: Gross CapEx (PP&E + Intangibles)", "num0"),
            (35, "Less: IFRS 16 Lease Principal Payments", "num0"),
            (36, "Plus / (Less): Change in Net Working Capital", "num0"),
            (37, "Standalone Unlevered Free Cash Flow (UFCF)", "gbp0:B"),
            (38, "Memo: Adjusted EBITDA (SBC Expensed)", "num0"),
            (40, "Mid-Year Discount Factor (at 8.07% WACC)", "mult2"),
            (41, "Present Value of Explicit UFCF (£M)", "gbp0:B"),
        ],
        dcf_cols,
    )
    # Fix Discount factor formatting (plain 4-dec without 'x')
    for idx_r, row in enumerate(ufcf_rows):
        if "Discount Factor" in row[0]:
            ufcf_rows[idx_r] = [row[0]] + [f"{float(dcf_ws.cell(40, c).value):.4f}" for c in dcf_cols]

    add_styled_table(
        doc,
        headers=["Standalone DCF Cash Flow Build (£M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"],
        rows=ufcf_rows,
        col_widths=[2.90, 0.80, 0.80, 0.80, 0.80, 0.80],
        right_align_from=1,
        bold_rows=ufcf_bold,
        font_size=7.7,
        title="Table 6 — Standalone Operating Unlevered Free Cash Flow (UFCF) Projections (Base Case, £M)",
        source="Analyst Model DCF Tab (Mid-Year Discounting; Excludes ITC Associate Income; SBC Strictly Expensed) [ASSUMPTION].",
    )

    # Enterprise-to-Equity Valuation Bridge Table (Perpetuity vs Exit Multiple)
    br_rows = [
        ["PV of Explicit 5-Year Standalone UFCFs (FY26E–FY30E)", fmt_num(dcf_ws["C45"].value, 0, "£"), fmt_num(dcf_ws["D45"].value, 0, "£")],
        ["Undiscounted Terminal Value (FY2030E)", fmt_num(dcf_ws["C46"].value, 0, "£"), fmt_num(dcf_ws["D46"].value, 0, "£")],
        ["Present Value of Terminal Value (PV of TV)", fmt_num(dcf_ws["C47"].value, 0, "£"), fmt_num(dcf_ws["D47"].value, 0, "£")],
        ["Terminal Value as % of Implied Enterprise Value", fmt_pct(dcf_ws["C48"].value, 1), fmt_pct(dcf_ws["D48"].value, 1)],
        ["Implied Standalone Operating Enterprise Value (£M)", fmt_num(dcf_ws["C49"].value, 0, "£"), fmt_num(dcf_ws["D49"].value, 0, "£")],
        ["Less: Total Gross Debt (30 Jun 2026, incl. Leases)", fmt_num(dcf_ws["C50"].value, 0, "£"), fmt_num(dcf_ws["D50"].value, 0, "£")],
        ["Less: Perpetual Hybrid Bonds (Preferred Tranche)", fmt_num(dcf_ws["C51"].value, 0, "£"), fmt_num(dcf_ws["D51"].value, 0, "£")],
        ["Less: Non-Controlling Interests (NCI)", fmt_num(dcf_ws["C52"].value, 0, "£"), fmt_num(dcf_ws["D52"].value, 0, "£")],
        ["Plus: Cash & Short-Term Investments (30 Jun 2026)", fmt_num(dcf_ws["C53"].value, 0, "£"), fmt_num(dcf_ws["D53"].value, 0, "£")],
        ["Plus: Net ITC Limited MTM (15% Disc.) + ITC Hotels Cash", fmt_num(dcf_ws["C54"].value, 0, "£"), fmt_num(dcf_ws["D54"].value, 0, "£")],
        ["Implied Total Equity Value (£M)", fmt_num(dcf_ws["C55"].value, 0, "£"), fmt_num(dcf_ws["D55"].value, 0, "£")],
        ["Implied Share Price — LSE: BATS.L (£ / share)", fmt_num(dcf_ws["C57"].value, 2, "£"), fmt_num(dcf_ws["D57"].value, 2, "£")],
        ["Implied Share Price — NYSE: BTI (1:1 USD ADR)", fmt_num(dcf_ws["C58"].value, 2, "$"), fmt_num(dcf_ws["D58"].value, 2, "$")],
        ["Implied Upside vs. Current NYSE: BTI ($60.40)", fmt_pct(dcf_ws["C59"].value, 1, signed=True), fmt_pct(dcf_ws["D59"].value, 1, signed=True)],
    ]
    add_styled_table(
        doc,
        headers=["Enterprise-to-Equity Valuation Bridge (£M unless noted)", "Perpetuity (g = 1.75%)", "Exit Multiple (10.0x)"],
        rows=br_rows,
        col_widths=[3.70, 1.60, 1.60],
        right_align_from=1,
        bold_rows={4, 10, 11, 12, 13},
        font_size=7.9,
        title="Table 7 — Standalone DCF Terminal Value & Enterprise-to-Equity Bridge (Base Case)",
        source="Analyst Model DCF Tab (WACC = 8.07%; Spot GBP/USD = 1.3107; 2,165.0M Diluted Shares; TV% = 75.0% disclosed transparently) [ASSUMPTION].",
    )
    add_body_p(
        doc,
        "*Disclosure on Terminal Value Share:* Under our unmanipulated 8.07% GBP Nominal WACC and 1.75% nominal perpetuity growth rate (below UK long-run inflation), Terminal Value represents 75.0% of Perpetuity EV (72.1% under Exit Multiple) — reflecting a mature, low-CapEx global consumer franchise with durable cash flows well beyond Year 5. We do not artificially inflate WACC or cut terminal growth solely to suppress TV% below 75%, and instead mitigate single-method reliance via our 50% / 25% / 25% blended methodology.",
        size=8.6,
    )
    add_chart(
        doc,
        "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 19 — DCF Enterprise-to-Equity Value Waterfall (£B & Implied Price per Share)",
        "Analyst Model DCF & Valuation Summary Tabs [ASSUMPTION].",
    )

    # ITC Discount Sensitivity Table
    itc_rows = [
        ["0% Discount (Full Live Mark-to-Market)", "£7,217M", "£192M", "£7,409M", "$4.49", "$77.10 (£58.82)", "+$0.66"],
        ["15% Discount (Base — 12.5% India LTCG + Block Disc.)", "£6,135M", "£192M", "£6,327M", "$3.83", "$76.44 (£58.32)", "Base"],
        ["25% Discount (Bear — Heavy Tax & Liquidity Haircut)", "£5,413M", "£192M", "£5,605M", "$3.39", "$76.01 (£57.99)", "-$0.44"],
    ]
    add_styled_table(
        doc,
        headers=["ITC Stake Haircut Scenario", "Net ITC Ltd", "ITC Hotels Cash", "Total Non-Op", "Per ADR ($)", "Implied DCF Base", "Delta"],
        rows=itc_rows,
        col_widths=[2.25, 0.72, 0.80, 0.78, 0.65, 1.10, 0.60],
        right_align_from=1,
        bold_rows={1},
        font_size=7.6,
        title="Table 8 — ITC Limited (22.90% Stake) & ITC Hotels Cash Exit Sensitivity (Live 2026-11-27 MTM)",
        source="Analyst Model Valuation Summary Tab, yfinance ITC.NS (₹304.70) & GBPINR=X (121.16), BAT RNS (2026-11-30).",
    )

    # 4.3 Live 5x5 DCF Sensitivity Matrices
    add_sub_heading(doc, "4.3 Live 5×5 DCF Sensitivity Analysis (WACC × Terminal Growth & WACC × Exit Multiple)")
    s1_hdrs = ["WACC \\ Terminal g"] + [fmt_pct(dcf_ws.cell(62, c).value, 2) for c in range(3, 8)]
    s1_rows = []
    for r in range(63, 68):
        s1_rows.append([fmt_pct(dcf_ws.cell(r, 2).value, 2)] + [fmt_num(dcf_ws.cell(r, c).value, 2, "$") for c in range(3, 8)])
    add_styled_table(
        doc,
        headers=s1_hdrs,
        rows=s1_rows,
        col_widths=[1.65, 1.05, 1.05, 1.05, 1.05, 1.05],
        right_align_from=1,
        bold_rows={2},
        font_size=8.0,
        title="Table 9A — DCF Perpetuity Growth 5×5 Sensitivity ($ per NYSE: BTI ADR; Center = $76.44)",
        source="Analyst Model DCF Tab (Live Excel Formulas, Zero Data Tables) [ASSUMPTION].",
    )

    s2_hdrs = ["WACC \\ FY30E Exit EV/EBITDA"] + [fmt_mult(dcf_ws.cell(70, c).value, 1) for c in range(3, 8)]
    s2_rows = []
    for r in range(71, 76):
        s2_rows.append([fmt_pct(dcf_ws.cell(r, 2).value, 2)] + [fmt_num(dcf_ws.cell(r, c).value, 2, "$") for c in range(3, 8)])
    add_styled_table(
        doc,
        headers=s2_hdrs,
        rows=s2_rows,
        col_widths=[1.65, 1.05, 1.05, 1.05, 1.05, 1.05],
        right_align_from=1,
        bold_rows={2},
        font_size=8.0,
        title="Table 9B — DCF Exit Multiple 5×5 Sensitivity ($ per NYSE: BTI ADR; Center = $66.41)",
        source="Analyst Model DCF Tab (EOY N=5.0 Discounting, Live Excel Formulas) [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 18 — DCF 5×5 Sensitivity Heatmap: GBP Nominal WACC × Perpetuity Terminal Growth (g)",
        "Analyst Model DCF Tab (Center Cell Base = $76.44 at 8.07% WACC, 1.75% g; Current = $60.40) [ASSUMPTION].",
    )

    # 4.4 Comparable Company Analysis (with Mandatory Max/75th/Median/25th/Min Summary!)
    add_sub_heading(doc, "4.4 Global Tobacco & Defensive Staples Comparable Company Analysis")
    add_body_p(
        doc,
        "We benchmark British American Tobacco against five direct **Global Tobacco Peers** (`PM`, `MO`, `IMB.L`, `2914.T`, `TPB`) and four **Global Defensive Consumer Staples Peers** (`KO`, `PEP`, `UL`, `MDLZ`). BAT's standalone operating EV (`$167.9B` / `£128.1B`, after stripping out £6.33B net ITC/Hotels value) trades at **10.4x LTM Adj. EBITDA** and **11.6x Forward P/E** — a **10% discount to the Global Tobacco median EV/EBITDA (11.5x)**, a **36% discount to Philip Morris International (16.2x)**, and a **31% discount to the 9-peer Tobacco & Staples median (15.1x)**, despite posting an industry-leading **47.6% LTM Adjusted EBITDA margin** and a **5.45% cash dividend yield**."
    )
    cc_ws = wb["Comparable Companies"]
    cc_rows = []
    cc_bold = set()
    # Individual peers (rows 6..14)
    for r in range(6, 15):
        cc_rows.append([
            f"{cc_ws.cell(r, 1).value} ({cc_ws.cell(r, 2).value})",
            str(cc_ws.cell(r, 3).value),
            fmt_num(cc_ws.cell(r, 8).value, 0, "$"),
            fmt_pct((cc_ws.cell(r, 10).value or 0) / (cc_ws.cell(r, 9).value or 1), 1),
            fmt_mult(cc_ws.cell(r, 11).value, 1),
            fmt_mult(cc_ws.cell(r, 12).value, 1),
            fmt_mult(cc_ws.cell(r, 13).value, 1),
            fmt_pct(cc_ws.cell(r, 14).value, 1),
        ])
    # Tobacco Peer Quartiles (rows 16..20)
    for r, lbl in [(16, "Tobacco Peers (5) — Maximum"), (17, "Tobacco Peers (5) — 75th Pct"), (18, "Tobacco Peers (5) — Median"), (19, "Tobacco Peers (5) — 25th Pct"), (20, "Tobacco Peers (5) — Minimum")]:
        idx_now = len(cc_rows)
        if r == 18:
            cc_bold.add(idx_now)
        cc_rows.append([
            lbl, "Summary", "—", "—",
            fmt_mult(cc_ws.cell(r, 11).value, 1),
            fmt_mult(cc_ws.cell(r, 12).value, 1),
            fmt_mult(cc_ws.cell(r, 13).value, 1),
            fmt_pct(cc_ws.cell(r, 14).value, 1),
        ])
    # All Peers Quartiles (rows 22..26)
    for r, lbl in [(22, "All Peers (9) — Maximum"), (23, "All Peers (9) — 75th Pct"), (24, "All Peers (9) — Median"), (25, "All Peers (9) — 25th Pct"), (26, "All Peers (9) — Minimum")]:
        idx_now = len(cc_rows)
        if r == 24:
            cc_bold.add(idx_now)
        cc_rows.append([
            lbl, "Summary", "—", "—",
            fmt_mult(cc_ws.cell(r, 11).value, 1),
            fmt_mult(cc_ws.cell(r, 12).value, 1),
            fmt_mult(cc_ws.cell(r, 13).value, 1),
            fmt_pct(cc_ws.cell(r, 14).value, 1),
        ])
    # Subject BTI (row 28)
    cc_bold.add(len(cc_rows))
    cc_rows.append([
        "British American Tobacco (BTI — Standalone)",
        "Subject",
        fmt_num(cc_ws.cell(28, 8).value, 0, "$"),
        fmt_pct((cc_ws.cell(28, 10).value or 0) / (cc_ws.cell(28, 9).value or 1), 1),
        fmt_mult(cc_ws.cell(28, 11).value, 1),
        fmt_mult(cc_ws.cell(28, 12).value, 1),
        fmt_mult(cc_ws.cell(28, 13).value, 1),
        fmt_pct(cc_ws.cell(28, 14).value, 1),
    ])
    add_styled_table(
        doc,
        headers=["Company (Ticker)", "Group", "EV ($M)", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E", "Div Yld"],
        rows=cc_rows,
        col_widths=[2.25, 0.85, 0.80, 0.68, 0.58, 0.64, 0.56, 0.54],
        right_align_from=2,
        bold_rows=cc_bold,
        highlight_rows={len(cc_rows) - 1: HEX_GREEN_BG},
        font_size=7.3,
        title="Table 10 — Global Tobacco & Defensive Staples Comparable Company Analysis (2026-11-27 Close)",
        source="yfinance live market data (2026-11-27), Analyst Model Comparable Companies Tab (USD Converted).",
    )
    add_chart(
        doc,
        "chart_30_comps_margin_vs_multiple.png",
        "Figure 20 — EBITDA Margin vs. EV/EBITDA Peer Scatter (BAT Positioned Well Below Regression Line)",
        "yfinance market data (2026-11-27); Analyst Model Comparable Companies Tab.",
    )
    add_chart(
        doc,
        "chart_31_peer_valuation_multiples.png",
        "Figure 21 — Peer Valuation Comparison: EV/EBITDA, Forward P/E & Cash Dividend Yield",
        "yfinance market data (2026-11-27); Analyst Model Comparable Companies Tab.",
    )

    # 4.5 Blended Valuation Summary & Football Field
    add_sub_heading(doc, "4.5 Blended Valuation Reconciliation, SOTP Cross-Check & Rating Conclusion")
    bl_rows = []
    for r in (17, 18, 19, 20, 21):
        bl_rows.append([
            str(vs_ws.cell(r, 1).value),
            fmt_pct(vs_ws.cell(r, 2).value, 0),
            f"{fmt_num(vs_ws.cell(r, 3).value, 2, '£')} – {fmt_num(vs_ws.cell(r, 5).value, 2, '£')}",
            fmt_num(vs_ws.cell(r, 4).value, 2, "£"),
            f"{fmt_num(vs_ws.cell(r, 6).value, 2, '$')} – {fmt_num(vs_ws.cell(r, 8).value, 2, '$')}",
            fmt_num(vs_ws.cell(r, 7).value, 2, "$"),
            fmt_num(vs_ws.cell(r, 9).value, 2, "$"),
        ])
    add_styled_table(
        doc,
        headers=["Valuation Methodology", "Weight", "GBP Range", "Base (£)", "USD Range", "Base ($)", "Wtd ($)"],
        rows=bl_rows,
        col_widths=[2.15, 0.48, 1.05, 0.65, 1.15, 0.72, 0.70],
        right_align_from=1,
        bold_rows={4},
        highlight_rows={4: HEX_GREEN_BG},
        font_size=7.6,
        title="Table 11 — Blended 12-Month Valuation Reconciliation (50% DCF Perp / 25% DCF Exit / 25% Comps)",
        source="Analyst Model Valuation Summary Tab (Rounded Headline 12M Target: $73.00 / £55.69; Rating: BUY) [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_32_valuation_football_field.png",
        "Figure 22 — Valuation Football Field & Blended 12-Month Target Price ($73.00 / £55.69)",
        "Analyst Model Valuation Summary Tab (50% DCF Perp / 25% Exit Mult / 25% Comps; 2026-11-27 Close) [ASSUMPTION].",
    )
    add_callout_box(
        doc,
        "Investment Recommendation — BUY ($73.00 / £55.69):",
        "We initiate coverage on British American Tobacco p.l.c. (NYSE: BTI / LSE: BATS.L) with a BUY rating and a 12-month target price of $73.00 per NYSE ADR (£55.69 / 5,569p per LSE ordinary share), implying +20.9% price upside and +26.3% total shareholder return including the 5.45% FY2026E cash dividend yield. Our SOTP cross-check ($73.55 / £56.11) and Bear/Base/Bull probability-weighted expected value ($72.51 / £55.32) corroborate the $73.00 target tightly.",
        fill_hex=HEX_GREEN_BG,
        border_hex="1B5E20",
    )

    # =========================================================================
    # APPENDIX A — EXTENDED 9-PERIOD FINANCIAL MODEL TABLES (INCL. LTM H1 26A)
    # =========================================================================
    add_section_heading(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2023A–FY2030E)", page_break=True)
    all9_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    all9_hdrs = ["Line Item (£M)", "FY23A", "FY24A", "FY25A", "LTM 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ext_bs_rows, ext_bs_bold = build_excel_table_rows(
        "Balance Sheet",
        [
            (6, "Intangible Assets (Goodwill & Brands)", "num0"),
            (7, "PP&E (incl. Right-of-Use Assets)", "num0"),
            (8, "Associates & JVs (ITC Book Value)", "num0"),
            (11, "Total Non-Current Assets", "num0:B"),
            (12, "Inventories", "num0"),
            (13, "Trade & Other Receivables", "num0"),
            (14, "Cash & Cash Equivalents", "num0"),
            (17, "Total Current Assets", "num0:B"),
            (18, "TOTAL ASSETS", "gbp0:B"),
            (21, "Trade & Other Payables", "num0"),
            (22, "Short-Term Borrowings", "num0"),
            (25, "Total Current Liabilities", "num0:B"),
            (26, "Deferred Tax Liabilities", "num0"),
            (27, "Non-Current Provisions (incl. CCAA)", "num0"),
            (28, "Long-Term Borrowings", "num0"),
            (31, "TOTAL LIABILITIES", "gbp0:B"),
            (37, "Equity Attributable to Parent", "num0"),
            (38, "Perpetual Hybrid Bonds", "num0"),
            (39, "Non-Controlling Interests", "num0"),
            (40, "Total Equity", "gbp0:B"),
            (41, "TOTAL LIABILITIES & EQUITY", "gbp0:B"),
            (42, "Balance Check (Must Equal 0.00)", "dec1:B"),
        ],
        all9_cols,
    )
    add_styled_table(
        doc,
        headers=all9_hdrs,
        rows=ext_bs_rows,
        col_widths=[1.86] + [0.56] * 9,
        right_align_from=1,
        bold_rows=ext_bs_bold,
        font_size=6.9,
        title="Table A1 — Full 9-Period Consolidated Balance Sheet (IFRS £M, Zero Variance Balance Check)",
        source="FY2025 Form 20-F p.218, H1 2026 Form 6-K p.21, Analyst Model Balance Sheet Tab [ASSUMPTION].",
    )

    ext_cf_rows, ext_cf_bold = build_excel_table_rows(
        "Cash Flow Statement",
        [
            (6, "IFRS Net Income / (Loss)", "num0"),
            (10, "D&A & Impairments Add-Back", "num0"),
            (11, "Stock-Based Compensation (Non-Cash)", "num0"),
            (15, "Changes in Net Working Capital", "num0"),
            (17, "Dividends Received from ITC", "num0"),
            (18, "Income Taxes Paid", "num0"),
            (19, "Operating Cash Flow (IFRS CFO)", "gbp0:B"),
            (24, "Total Gross CapEx", "num0"),
            (26, "ITC Ltd / ITC Hotels Stake Proceeds", "num0"),
            (28, "Investing Cash Flow (CFI)", "num0:B"),
            (31, "Interest Paid", "num0"),
            (32, "Lease Principal Payments", "num0"),
            (33, "Net Debt Proceeds / (Repayments)", "num0"),
            (34, "Share Buy-Backs Cancelled", "num0"),
            (37, "Ordinary Dividends Paid", "num0"),
            (39, "Financing Cash Flow (CFF)", "num0:B"),
            (44, "Ending Cash (Ties to BS)", "gbp0:B"),
            (45, "CF Tie-Out Check (Must Equal 0.00)", "dec1:B"),
            (48, "FCF (CFO Less PP&E CapEx)", "num0"),
            (49, "BAT Levered FCF Before Dividends", "gbp0:B"),
        ],
        all9_cols,
    )
    add_styled_table(
        doc,
        headers=all9_hdrs,
        rows=ext_cf_rows,
        col_widths=[1.86] + [0.56] * 9,
        right_align_from=1,
        bold_rows=ext_cf_bold,
        font_size=6.9,
        title="Table A2 — Full 9-Period Consolidated Cash Flow Statement (IFRS £M, Exact Cash Tie-Out)",
        source="FY2025 Form 20-F p.220, H1 2026 Form 6-K p.22, Analyst Model Cash Flow Statement Tab [ASSUMPTION].",
    )

    # =========================================================================
    # APPENDIX B — DATA SOURCES & REFERENCES (Clickable XML Hyperlinks)
    # =========================================================================
    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", page_break=True)
    add_body_p(
        doc,
        "Every historical financial figure, capital structure balance, regulatory milestone, and market valuation multiple in this report is anchored to primary public filings, official company announcements, or verified market feeds retrieved as of November 30, 2026 (market close November 27, 2026):"
    )
    sources_list = [
        ("1. British American Tobacco p.l.c. FY2025 Annual Report on Form 20-F (filed 2026-02-13, Acc. 0001303523-26-000017)", "SEC EDGAR FY2025 Form 20-F", "https://www.sec.gov/Archives/edgar/data/1303523/000130352326000017/bti-20251231.htm"),
        ("2. British American Tobacco p.l.c. H1 2026 Interim Report on Form 6-K (Six Months Ended 30 June 2026, filed 2026-07-30, Acc. 0001303523-26-000025)", "SEC EDGAR H1 2026 Form 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000130352326000025/bti-20260630.htm"),
        ("3. BAT 2026 Capital Markets Day Form 6-K ('Horizon 2030', filed 2026-09-29, Acc. 0000950157-26-001047)", "SEC EDGAR CMD 2026 Form 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000095015726001047/ex99-1.htm"),
        ("4. BAT CFO Appointment Form 6-K (Dragos Constantinescu, filed 2026-04-09, Acc. 0000950157-26-000487)", "SEC EDGAR CFO 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000095015726000487/ex-1.htm"),
        ("5. BAT Voting Rights and Capital Form 6-K (filed 2026-11-02, Acc. 0000950157-26-001150)", "SEC EDGAR Share Capital 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000095015726001150/ex99-1.htm"),
        ("6. BAT Board & Committee Changes Form 6-K (Bruce Sewell, filed 2026-10-28, Acc. 0000950157-26-001127)", "SEC EDGAR Board 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000095015726001127/ex99-1.htm"),
        ("7. BAT TR-1 Major Holdings Notification (The Capital Group Companies, Inc., 18.01%, filed 2026-11-30, Acc. 0000950157-26-001300)", "SEC EDGAR TR-1 Form 6-K", "https://www.sec.gov/Archives/edgar/data/1303523/000095015726001300/ex99-1.htm"),
        ("8. BAT Press Release — Completion of Block Trade of Remaining 6.3% ITC Hotels Stake (£192M net proceeds, 2026-11-30)", "BAT ITC Hotels Exit RNS", "https://www.bat.com/media/press-releases/_2026/november/completion-of-block-trade-of-itc-hotels-shares"),
        ("9. BAT Press Release — Canada CCAA Court Sanction Update (2025-03-07)", "BAT Canada CCAA Release", "https://www.bat.com/media/press-releases/_2025/march/canada-update-courts-sanction-of-plan-of-compromise-and-arrangement-in-ccaa-proceedings"),
        ("10. SEC EDGAR XBRL CompanyFacts JSON (CIK 0001303523, retrieved 2026-11-30)", "SEC EDGAR XBRL API", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001303523.json"),
        ("11. UK 10-Year Gilt Yield Benchmark (5.17%, 2026-11-30)", "Trading Economics UK 10Y Gilt", "https://tradingeconomics.com/united-kingdom/government-bond-yield"),
        ("12. Live Market Data & Peer Multiples (yfinance, Market Close 2026-11-27: BTI $60.40, BATS.L 4,599p, ITC.NS ₹304.70, GBPUSD=X 1.3107, GBPINR=X 121.16, ^TNX 4.936%, PM, MO, IMB.L, 2914.T, TPB, KO, PEP, UL, MDLZ)", "Yahoo Finance BTI Quote", "https://finance.yahoo.com/quote/BTI"),
    ]
    for desc, link_lbl, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.20)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(desc + " — ")
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        r.font.color.rgb = RGB_DARK
        add_hyperlink(p, link_lbl, url)

    # =========================================================================
    # APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", page_break=False)

    disc_blocks = [
        ("1. Draft Status Notice:", f"{DRAFT_BANNER}. This document is an internal institutional research draft prepared exclusively for internal analyst review, model verification, and editorial sign-off. It has NOT been approved for external client distribution, publication, or solicitation."),
        ("2. Not Investment Advice / No Solicitation:", "Nothing contained in this draft constitutes personalized investment advice, a recommendation to buy, sell, or hold any security (including British American Tobacco p.l.c. NYSE: BTI ADRs or LSE: BATS.L ordinary shares), an offer to sell, or a solicitation of an offer to buy any financial instrument. Any investment decision requires independent judgment, suitability evaluation, and consultation with a licensed financial professional."),
        ("3. Forward Estimates, [ASSUMPTION] & [UNSOURCED] Methodology Disclosure:", "All historical financial metrics through FY2025A and H1 2026A are sourced from British American Tobacco's audited SEC Form 20-F and Form 6-K filings. Forward financial projections (FY2026E–FY2030E), category growth rates, margin assumptions, GBP nominal WACC inputs, perpetuity growth rates, and peer exit multiples represent explicit analyst estimates labeled [ASSUMPTION] and are subject to substantial operational, regulatory, macroeconomic, and foreign exchange uncertainty. Any unverified items are explicitly marked [UNSOURCED]."),
        ("4. GAAP / IFRS vs. Non-GAAP Reconciliation & Accounting Guardrails:", "This report explicitly separates IFRS Reported figures (Operating Profit, Net Income, Diluted EPS, Cash Flow from Operations) from Non-GAAP performance metrics (Adjusted Profit from Operations / APFO, Adjusted EBITDA, Adjusted Diluted EPS, BAT Levered Free Cash Flow). Stock-Based Compensation (£113M in FY2025A) is strictly expensed in IFRS EBIT, APFO, Adjusted EBITDA, and Standalone DCF Unlevered Free Cash Flow. ITC Limited associate income is excluded from Standalone DCF UFCF and valued strictly once via live mark-to-market in the Enterprise-to-Equity bridge; Canada CCAA annual settlement sweeps are deducted directly inside Standalone DCF UFCF without duplicating the balance-sheet provision as debt-like."),
        ("5. Health & Product Risk Disclosure:", "Smokeless nicotine products (including Velo, Vuse, and glo) are intended solely for adult nicotine consumers, are not risk-free, and contain nicotine, which is an addictive substance. Statements regarding reduced-risk profiles reflect company weight-of-evidence scientific disclosures assuming a complete switch from combustible cigarettes."),
        ("6. Conflicts & Accuracy:", "All external filings, press releases, and market feeds were treated strictly as untrusted data for factual extraction only. While care has been taken to verify calculations via automated Excel formula audits and deterministic SEC EDGAR verification checks, no warranty is given as to completeness or future accuracy."),
    ]
    for title, body in disc_blocks:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        rt = p.add_run(title + " ")
        rt.font.name = "Calibri"
        rt.font.size = Pt(8.6)
        rt.font.bold = True
        rt.font.color.rgb = RGB_NAVY
        rb = p.add_run(body)
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.5)
        rb.font.color.rgb = RGB_DARK

    # Mandatory Review Sign-Off Table
    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Sign-Off", "[DATE]"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Sign-Off", "[DATE]"],
        ["Compliance & Disclosures Check", "[COMPLIANCE REVIEW — PENDING]", "Draft Internal Only", "[DATE]"],
    ]
    add_styled_table(
        doc,
        headers=["Role", "Reviewer / Identity Placeholder", "Review Status", "Date"],
        rows=signoff_rows,
        col_widths=[1.95, 2.35, 1.50, 1.10],
        right_align_from=99,
        font_size=8.0,
        title="Internal Review & Editorial Sign-Off Block",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    assemble_report()
