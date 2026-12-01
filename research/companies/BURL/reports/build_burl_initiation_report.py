#!/usr/bin/env python3
"""
Burlington Stores, Inc. (NYSE: BURL) — Task 5 Programmatic Institutional DOCX Assembler
Generates: research/companies/BURL/reports/BURL_Initiation_Report_2026-11-30.docx
Integrates:
  - Task 1 prose (BURL_Research_Document_2026-11-30.md) converted cleanly to native Word styles
  - Task 2 & 3 Excel tables extracted live from BURL_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 3 valuation narrative (BURL_Valuation_Analysis_2026-11-30.md)
  - All 24 high-resolution 300 DPI PNG charts from reports/charts/
  - Mandatory Disclosures & Important Disclaimers + Clickable SEC EDGAR References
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

REPO_ROOT = Path(__file__).resolve().parents[4]
COMP_DIR = REPO_ROOT / "research" / "companies" / "BURL"
DATA_DIR = COMP_DIR / "data"
MODEL_PATH = COMP_DIR / "models" / "BURL_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports" / "BURL_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports" / "BURL_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COMP_DIR / "reports" / "charts"
OUT_DOCX = COMP_DIR / "reports" / "BURL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
HL_HEX = "BDD7EE"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1A, 0x1A, 0x1A)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x1B, 0x6E, 0x32)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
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
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into Word runs — ZERO raw tokens left."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", text)
    text = text.replace("`", "")
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            seg = text[pos:m.start()].replace("**", "")
            if seg:
                r = p.add_run(seg)
                r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2].replace("**", ""))
            r.bold = True
        else:
            r = p.add_run(tok[1:-1].replace("**", ""))
            r.italic = True
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("**", "")
        if tail:
            r = p.add_run(tail)
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color


def add_h1(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY


def add_h3(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = RGB_DARK


def add_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "•", size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    sym_r = p.add_run(f"{symbol} ")
    sym_r.font.name = "Calibri"; sym_r.font.size = Pt(size); sym_r.font.bold = True; sym_r.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=size)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.bold = True; cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.italic = True; sr.font.color.rgb = RGB_MUTED


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    title: str | None = None,
    source: str | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    col_widths: list[float] | None = None,
) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"; tr.font.size = Pt(9.5); tr.font.bold = True; tr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Repeat header across pages
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    for c_idx, h in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("**", "").replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    hl = highlight_rows or set()
    for r_idx, rdata in enumerate(rows):
        row_obj = tbl.rows[1 + r_idx]
        is_hl = r_idx in hl
        bg = HL_HEX if is_hl else (ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(rdata):
            cell = row_obj.cells[c_idx]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_hl
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if col_widths:
        for row_obj in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row_obj.cells[c_idx].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(1.5)
        sp.paragraph_format.space_after = Pt(5.5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.italic = True; sr.font.color.rgb = RGB_MUTED


def render_md_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---" or line.startswith(">"):
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_h2(doc, title)
            if title in hooks:
                fn, cap, src = hooks[title]
                add_chart(doc, fn, cap, src)
            i += 1
            continue
        if line.startswith("### "):
            add_h3(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5); p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
            r = p.add_run(line[5:].strip())
            r.font.name = "Calibri"; r.font.size = Pt(10.0); r.font.bold = True; r.font.color.rgb = RGB_NAVY
            i += 1
            continue
        # Markdown table
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hl_set = set()
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    if any(k in cells[0].lower() for k in ("total", "median", "blended", "headline", "burlington (`burl`)", "probability-weighted")):
                        hl_set.add(len(body))
                    body.append(cells[:len(headers)])
                add_styled_table(doc, headers, body, highlight_rows=hl_set, font_size=7.6)
            continue
        # Bullet or numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), symbol="•")
            i += 1
            continue
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}.")
            i += 1
            continue
        # Regular paragraph
        add_para(doc, line)
        i += 1


def extract_sections(md_path: Path) -> dict[str, str]:
    txt = md_path.read_text(encoding="utf-8")
    parts = re.split(r"(?m)^## ", txt)
    out = {}
    for p in parts[1:]:
        hdr = p.splitlines()[0].strip()
        body = "\n".join(p.splitlines()[1:]).strip()
        out[hdr] = body
    return out


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())

    t1_secs = extract_sections(RESEARCH_MD)

    doc = Document()
    # Page setup: Letter, 0.75" top/bottom, 0.85" left/right -> 6.8" usable text width (charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.68)
        sec.bottom_margin = Inches(0.68)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("Burlington Stores, Inc. (NYSE: BURL)  |  INITIATING COVERAGE — BUY ($281.00 Target)  |  November 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = RGB_MUTED

        # Running footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = RGB_MUTED
        add_field(ftr.add_run(), "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = RGB_MUTED
        add_field(ftr.add_run(), "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.font.bold = True; ffr.font.color.rgb = RGB_RED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE SUMMARY
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.bold = True; br.font.color.rgb = RGB_WHITE

    # Title Banner
    t_tbl = doc.add_table(rows=1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = t_tbl.rows[0].cells[0], t_tbl.rows[0].cells[1]
    shade_cell(c_left, NAVY_HEX); shade_cell(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_right, top=80, bottom=80, left=60, right=100)
    c_left.width = Inches(4.6); c_right.width = Inches(2.2)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
    r_ic = pl.add_run("INITIATING COVERAGE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(10); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = pl.add_run("Burlington Stores, Inc. (NYSE: BURL)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(17); r_co.font.bold = True; r_co.font.color.rgb = RGB_WHITE
    r_sub = pl.add_run("Off-Price Margin Catch-Up Meets Imminent CapEx-to-FCF Inflection; Initiate BUY")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.font.italic = True; r_sub.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    r_rt = pr.add_run("RATING: BUY\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(15); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xA9, 0xDF, 0xBF)
    r_tp = pr.add_run("12M Target: $281.00 (+16.8%)\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(10.5); r_tp.font.bold = True; r_tp.font.color.rgb = RGB_WHITE
    r_dt = pr.add_run("Spot (2026-11-30): $240.51\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.2); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Market Snapshot Strip
    meta_rows = [[
        "Current Price: $240.51",
        "12M Target: $281.00 (+16.8%)",
        "52W Range: $226.85–$378.33",
        "Mkt Cap: $15,384M ($15.38B)",
    ], [
        "Funded EV: $16,899M ($16.90B)",
        "Diluted Shares: 63.966M",
        "WACC / g: 10.51% / 2.75%",
        "Bear/Base/Bull: $197/$281/$370",
    ]]
    m_tbl = doc.add_table(rows=2, cols=4)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(m_tbl, border_color="D9E1F2")
    for ri, rvals in enumerate(meta_rows):
        for ci, txt in enumerate(rvals):
            cell = m_tbl.rows[ri].cells[ci]
            shade_cell(cell, SUBHDR_HEX if ri == 0 else ZEBRA_HEX)
            set_cell_margins(cell, top=32, bottom=32, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.bold = (ri == 0 or ci in (0, 3)); r.font.color.rgb = RGB_NAVY

    # Figure 1 Stock Chart on Page 1 (sized to keep full Table 1 cleanly on Page 1)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Burlington Stores (BURL) 24-Month Share Price vs. S&P 500 & SPDR Retail ETF (XRT)",
        "Yahoo Finance daily closing prices through 2026-11-30; 12M Target $281.00 (+16.8%).",
        width_in=4.45,
    )

    # 4 Quantified Square Thesis Bullets
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(1); p_th.paragraph_format.space_after = Pt(1.5)
    r_th = p_th.add_run("KEY INVESTMENT HIGHLIGHTS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.0); r_th.font.bold = True; r_th.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Fastest Pure-Play Off-Price Store Runway (1,330 -> 2,000 Stores):** Ending Q3 FY2026 with 1,330 stores (+118 net new YTD; FY26E guidance ~115 net new), Burlington's 25k–28k sq ft strip-center prototype and bankruptcy lease acquisitions (64 Bed Bath & Beyond + distressed boxes) drive an 8.6% 5-year revenue CAGR ($12.75B FY26E -> $19.27B FY31E) [ASSUMPTION].",
        "**Ex-Ross Stores Team Closing the 'Burlington 2.0' Margin Gap (7.5% -> 10.1% EBIT):** CEO Michael O'Sullivan (10-year Ross COO) and his ex-Ross C-suite have expanded GAAP EBIT margin +302 bps since FY22 (4.47% -> 7.49% FY25A / 8.14% LTM). Reserve inventory (35% of Q3 stock) and automated DC leverage lift EBIT margin to 10.13% by FY31E—still ~150–200 bps below TJX/ROST.",
        "**Imminent FY2027E–FY2031E CapEx-to-FCF Inflection ($220M -> $1,635M FCF):** Peak real-estate outlays (Ellabell GA DC, Buckeye AZ land, Q3 FY26 Philadelphia HQ purchase) roll off after FY26E (~$1,115M net CapEx), driving a 7.4x FCF surge that funds clean 2027 convertible retirement ($186.1M) and accelerated buybacks under the new $750M authorization.",
        "**Mispriced ~4–5x Discount to Off-Price Peers (BUY, $281 Target):** Trading at 11.4x LTM Funded EV/EBITDA (ex-ASC 842 leases) vs. TJX (16.9x) and ROST (16.4x) after a -36% pullback from $378.33, our 50/50 DCF/Comps blend yields $281.00 (+16.8%) with ~3.0x Bull/Bear skew ($370 Bull / $197 Bear).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.0)

    # Page 1 Financial Summary Table (FY2024A–FY2028E)
    p1_cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, except per-share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Ending Store Count", *[f"{int(round(ws_rev.cell(8, c).value)):,}" for c in p1_cols]],
        ["Total Revenue ($M)", *[fmt_m(ws_is.cell(7, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(8, c).value) for c in p1_cols]],
        ["Gross Margin ex-D&A (%)", *[fmt_pct(ws_is.cell(11, c).value) for c in p1_cols]],
        ["GAAP EBIT ($M) / Margin (%)", *[f"{fmt_m(ws_is.cell(18, c).value)} ({fmt_pct(ws_is.cell(19, c).value)})" for c in p1_cols]],
        ["GAAP EBITDA ($M)", *[fmt_m(ws_is.cell(35, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(32, c).value) for c in p1_cols]],
        ["Free Cash Flow ($M)", *[fmt_m(ws_cf.cell(33, c).value) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        title="Table 1 — Headline Financial Summary (Base Case, Fiscal Years Ending ~Jan 31)",
        source="BURL FY2025 Form 10-K, Q3 FY2026 Form 10-Q/8-K, BURL_Financial_Model_2026-11-30.xlsx [ASSUMPTION].",
        highlight_rows={1, 4, 6, 7},
        font_size=7.2,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(8)
    add_field(p_toc.add_run(), 'TOC \\o "1-2" \\h \\z \\u')

    add_para(
        doc,
        "Report Architecture Summary: Section 1 presents our Investment Thesis, Disconfirming Evidence, and Risk Matrix; Section 2 provides full Company 101 fundamentals (business model, corporate history, ex-Ross management team, 6-category merchandising mix, customers, off-price industry structure, 10-peer competitive landscape, and 2,000-store TAM); Section 3 details Historical Performance, 5-Year Projection Assumptions, Bear/Base/Bull Scenarios, and Integrated Financial Statements; Section 4 reconciles our Gross-Cap WACC (10.51%), Integrated DCF (Perpetuity & Exit Multiple), 11-Peer Comparable Companies (ex-ASC 842 Funded EV), and Blended $281.00 BUY Target Price; Appendices A–C provide Extended Schedules, Clickable SEC EDGAR References, and Mandatory Disclosures.",
        size=9.0,
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Key Risks")
    add_para(
        doc,
        "We initiate coverage of Burlington Stores, Inc. (NYSE: BURL) with a BUY rating and a 12-month target price of $281.00 (unrounded blended value $280.74), implying +16.8% upside from the November 30, 2026 closing price of $240.51. Following a -36.4% pullback from its 52-week high ($378.33), Burlington represents an attractive asymmetric entry into U.S. off-price retail's premier self-help compounding story. Unlike mature off-price titans TJX Companies (16.9x Funded EV/EBITDA) and Ross Stores (16.4x), Burlington trades at just 11.4x LTM Funded EV/EBITDA (10.0x FY27E) despite expanding its store base at ~9%–10% annually toward a 2,000-store U.S. target and executing a clear multi-year GAAP EBIT margin catch-up from 7.49% (FY2025A) toward 10.13% (FY2031E) under an executive team recruited directly from Ross Stores.",
    )

    add_h2(doc, "1.1 Four Quantified Investment Thesis Pillars")
    add_bullet(doc, "**Pillar 1 — Secular Share Capture & 50% Domestic Store White Space (1,330 -> 2,000 Stores):** Traditional U.S. department stores (Macy's, Kohl's, JCPenney) and bankrupt big-box chains (Bed Bath & Beyond, JOANN, Big Lots) continue donating both shoppers and prime suburban strip-center leases to off-price winners. Burlington opened 118 net new stores in 9M FY2026 alone to reach 1,330 stores across 47 states, D.C., and Puerto Rico. Its smaller 25,000–28,000 sq ft prototype unlocks secondary markets previously unviable for legacy 75k sq ft boxes, driving an 8.6% Base Case 5-year revenue CAGR ($12.75B FY26E -> $19.27B FY31E) [ASSUMPTION].", symbol="1.")
    add_bullet(doc, "**Pillar 2 — 'Burlington 2.0' Margin Catch-Up Executed by Ross Stores Alumni (+264 bps EBIT Expansion FY25A–FY31E):** CEO Michael O'Sullivan (former 10-year Ross Stores President/COO), President/COO Travis Marquette (former Ross CFO), CFO Kristin Wolfe (13-year Ross finance/ops leader), and CMO Jennifer Vecchio (14-year Ross merchant) have already expanded Burlington's GAAP EBIT margin +302 bps from 4.47% (FY22) to 7.49% (FY25A) and 8.14% LTM Q3 FY26. Through disciplined reserve buying (35% of Q3 inventory), assortment elevation, smaller-box occupancy savings, and automated distribution center leverage, we project Base Case GAAP EBIT margin reaching 10.13% by FY31E—still ~150–200 bps conservative relative to TJX (11.7%) and ROST (12.1%).", symbol="2.")
    add_bullet(doc, "**Pillar 3 — Imminent CapEx Normalization & 7.4x Free Cash Flow Inflection ($220M FY26E -> $1,635M FY31E):** Near-term free cash flow has been masked by a temporary three-year capital bulge—exercising the 2.06M sq ft Ellabell, GA DC purchase option, buying 178 acres in Buckeye, AZ for a 2028 Southwest DC, and closing the purchase of Burlington's new Philadelphia corporate headquarters in Q3 FY2026 (~$1,115M net / ~$1,160M gross CapEx in FY26E, 9.1% of sales). As gross CapEx normalizes toward 4.0% of sales by FY31E, FCF inflects sharply above $628M in FY27E and $1.63B by FY31E, enabling clean cash retirement of the $186.1M 2027 Convertible Notes and aggressive buybacks under the newly approved $750M repurchase authorization (November 18, 2026).", symbol="3.")
    add_bullet(doc, "**Pillar 4 — Compelling Relative Discount & Cost-of-Equity Re-Rating Optionality:** Standard market data feeds overstate Burlington's EV/EBITDA at ~14.3x by adding $4.01B of ASC 842 operating lease liabilities without adding back rent. Stripping operating leases uniformly across all 12 retail peers reveals BURL at 11.4x LTM Funded EV/EBITDA (10.0x FY27E)—a ~4.0x–5.0x discount to TJX/ROST. Moreover, BURL's 10.51% WACC is penalized by a 1.34 5-year Blume beta reflecting 2022's post-stimulus drawdown (3-year weekly beta is already 0.63); every -100 bps of WACC normalization adds +$40/share to Perpetuity DCF value.", symbol="4.")

    add_h2(doc, "1.2 Balanced Counter-Thesis & Disconfirming Evidence")
    add_para(
        doc,
        "Objectivity requires highlighting near-term friction visible in Q3 FY2026 results and Q4 FY2026 guidance (Form 8-K Ex-99.1, filed 2026-11-24). First, while 9M FY2026 comparable store sales rose +3% and Adjusted EBIT expanded +80 bps YoY, management guided Q4 FY2026 Adjusted EBIT margin down -80 to -100 bps YoY, absorbing an unanticipated $0.20/share of incremental freight and fuel costs alongside $35 million of Q2 IEEPA tariff-refund reinvestment. Second, Q3 FY2026 comparable store inventory rose +10% YoY (total inventory +16% to $1,925.0M), raising seasonal markdown risk if holiday traffic disappoints among inflation-strained low-income households. Third, unlike net-cash peers TJX and Ross Stores, Burlington carries $1,909.7M of funded debt (~1.0x Net Funded Debt / LTM EBITDA; 2.37x lease-adjusted Debt / EBITDAR), leaving less room for execution missteps. Our Bear Case ($197/share, -18.1%) explicitly models a low-income comp stall (+0.5%–1.5%) and margin stagnation near 8.0%.",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Verbatim Content + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company 101: Business Model, History, Management & Industry")

    sec2_order = [
        ("1. Company Overview", None),
        ("2. Company History", None),
        ("3. Management Team & Corporate Governance", ("chart_18_ownership_structure.png", "Figure 18 — Institutional & Insider Beneficial Ownership Structure (2026 DEF 14A)", "BURL 2026 DEF 14A Proxy Statement (filed 2026-04-02; record date March 25, 2026).")),
        ("4. Products & Services", ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Net Sales by Disclosed Product Category (FY2022A–FY2031E)", "BURL FY2023–FY2025 Form 10-Ks (Note 1/Item 1); FY26E–FY31E Base Case Model [ASSUMPTION].")),
        ("5. Customers & Go-to-Market", ("chart_04_geographic_store_footprint.png", "Figure 4 — Geographic Footprint: 100% U.S. & Puerto Rico Store Distribution (FY2025A)", "BURL FY2025 Form 10-K Item 1 (1,212 stores across 46 states, DC & PR; 1,330 stores by Q3 FY26).")),
        ("6. Industry Overview", ("chart_06_store_downsizing_productivity.png", "Figure 6 — 'Burlington 2.0' Format Evolution: Smaller Boxes Driving Higher Sales Productivity", "BURL FY2023–FY2025 Form 10-Ks & Revenue Model [ASSUMPTION].")),
        ("7. Competitive Landscape", ("chart_17_offprice_margin_catchup_vs_peers.png", "Figure 17 — Retail Peer Operating Margin Benchmarking: BURL Catch-Up Gap vs. ROST & TJX", "Yahoo Finance LTM data (2026-11-30) & BURL Financial Model [ASSUMPTION].")),
        ("8. Market Opportunity (TAM)", ("chart_05_store_count_runway_to_2000.png", "Figure 5 — Store Expansion Runway Toward 2,000-Store U.S. Target (FY2022A–FY2031E)", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q, Base Case Model [ASSUMPTION].")),
        ("9. Risk Assessment", None),
    ]
    for sec_key, chart_spec in sec2_order:
        if sec_key in t1_secs:
            clean_hdr = re.sub(r"^\d+\.\s*", "", sec_key)
            add_h2(doc, f"2.{sec_key.split('.')[0]} {clean_hdr}")
            render_md_section(doc, t1_secs[sec_key])
            if chart_spec:
                add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios")

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 FY2026A)")
    add_para(
        doc,
        "Burlington's audited historical track record demonstrates a textbook operational recovery from the FY2022 post-stimulus trough. After comparable store sales dropped -13% in FY2022 (net sales $8,684.5M, GAAP EBIT $388.6M / 4.47% margin), management re-centered on opening-price-point value, accelerated smaller-box openings via 64 acquired Bed Bath & Beyond leases, and delivered consecutive +4%, +4%, and +2% comps across FY2023–FY2025 while expanding store count from 927 to 1,212 (+30.7% in three years). Total revenue compounded at +9.9% annually from FY2022 ($8,702.6M) to FY2025 ($11,566.9M), and accelerated +11.1% YoY during the first nine months of FY2026 ($8,796.1M vs. $7,919.5M) on +3% comparable store sales and 118 net new store openings. Over the same span, GAAP Gross Margin (ex-D&A) expanded +388 bps from 40.57% (FY22A) to 44.45% (LTM Q3 FY26A, aided by $55.5M in Q2 FY26 IEEPA tariff refunds), driving GAAP EBIT up 2.6x from $388.6M to $1,012.5M (8.14% LTM margin) and GAAP Diluted EPS up 3.2x from $3.49 to $11.20 LTM.",
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Total Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q, Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_07_comp_store_sales_trajectory.png", "Figure 7 — Comparable Store Sales Trajectory: Post-2022 Reset & Bear/Base/Bull Forecast", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Guidance, Scenarios Tab [ASSUMPTION].")

    add_h2(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]")
    add_para(
        doc,
        "Our Base Case model anchors FY2026E directly on 9M FY2026 actuals plus management's Q4 FY2026 guidance (November 24, 2026 Form 8-K Ex-99.1) and models five full forward fiscal years (FY2027E–FY2031E) via live Excel formulas linked to the Scenarios tab:",
    )
    add_bullet(doc, "**Store Expansion & Revenue Build:** Base Case models +115 net new stores in FY26E (exact guidance), followed by +110 (FY27E), +110 (FY28E), +105 (FY29E), +105 (FY30E), and +100 (FY31E), lifting ending stores from 1,212 (FY25A) to **1,857 stores by FY31E** (~93% of management's 2,000-store U.S. target). Comparable store sales average +2.5%–3.0% (FY26E +2.5% midpoint of +2%–3% guidance), with new smaller-format stores opening at 78%–80% of legacy chain average volume—yielding **+10.2% FY26E revenue growth ($12,750.0M)** and an **8.62% 5-year CAGR to $19,274.8M in FY31E**.", symbol="•")
    add_bullet(doc, "**Gross Margin & SG&A Leverage:** Base Case Gross Margin (ex-D&A) expands +120 bps from 44.3% (FY26E, net of $35M Q4 tariff-refund reinvestment) to **45.5% in FY31E** via higher-margin Accessories/Shoes/Home mix, reserve buying discipline, and shorter inbound freight stem miles from the Ellabell, GA and Buckeye, AZ DCs. SG&A (inclusive of embedded SBC at 0.95% of sales and Product Sourcing Costs) leverages -90 bps from 32.8% (FY26E) to **31.9% (FY31E)** as bankruptcy dark-store rent fades and automated DC throughput scales. D&A peaks at 3.68% of sales in FY27E ($516.6M) before easing to 3.50% ($674.6M) in FY31E, lifting **GAAP EBIT margin from 7.93% (FY26E) to 10.13% ($1,952.8M) in FY31E** and **GAAP EBITDA margin from 11.55% to 13.63% ($2,627.4M)**.", symbol="•")
    add_bullet(doc, "**CapEx Normalization, FCF Inflection & Capital Allocation:** Gross CapEx steps down from **$1,160.3M (9.1% of sales, ~$1,107M net of $53.6M landlord allowances)** in FY26E—matching management's ~$1,115M net guidance inclusive of the Q3 Philadelphia HQ purchase—to **6.8% in FY27E ($954.6M)**, **5.4% in FY28E**, **4.7% in FY29E**, **4.3% in FY30E**, and **4.0% in FY31E ($771.0M)** as the Ellabell GA (FY26) and Buckeye AZ (FY28) DCs reach steady state. Free cash flow expands **7.4x** from **$219.5M (FY26E)** to **$628.3M (FY27E)** and **$1,634.7M (FY31E, 8.5% FCF margin)**, funding full cash repayment of the **$186.1M 2027 Convertible Notes** (Dec 2027) and **$2.86B** of cumulative FY26E–FY31E share repurchases (reducing diluted shares from 64.1M in FY25A to **54.0M by FY31E** and compounding **GAAP Diluted EPS at 18.0% annually** from $11.26 in FY26E to **$25.81 in FY31E**).", symbol="•")

    add_chart(doc, "chart_08_gross_margin_evolution.png", "Figure 8 — Gross Profit & Gross Margin (ex-D&A) Expansion (FY2022A–FY2031E)", "BURL Income Statement Tab [ASSUMPTION].")
    add_chart(doc, "chart_09_sga_leverage_and_ebit_catchup.png", "Figure 9 — 'Burlington 2.0' Operating Leverage: SG&A % vs. GAAP EBIT Margin Catch-Up", "BURL Income Statement Tab [ASSUMPTION] & Yahoo Finance LTM peer EBIT margins.")
    add_chart(doc, "chart_10_ebitda_and_ebitdar_growth.png", "Figure 10 — GAAP EBITDA & Lease-Adjusted EBITDAR Trajectory (FY2022A–FY2031E)", "BURL Income Statement Tab (SBC expensed) [ASSUMPTION].")
    add_chart(doc, "chart_11_diluted_eps_and_buybacks.png", "Figure 11 — GAAP Diluted EPS Compounding & Share Count Shrinkage via Buybacks", "BURL Income Statement Tab & $750M Authorization (2026-11-18) [ASSUMPTION].")

    # Full Income Statement Table (FY22A, FY23A, FY24A, FY25A, LTM, FY26E–FY31E -> select crisp 8-col view for portrait readability!)
    st_cols = [3, 4, 5, 6, 7, 8, 9, 12]  # FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY31E
    st_hdrs = ["Income Statement ($M, except EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY31E"]
    is_tbl_rows = [
        ["Total Revenue", *[fmt_m(ws_is.cell(7, c).value) for c in st_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(8, c).value) for c in st_cols]],
        ["Cost of Sales (ex-D&A)", *[fmt_m(ws_is.cell(9, c).value) for c in st_cols]],
        ["Gross Profit (ex-D&A)", *[fmt_m(ws_is.cell(10, c).value) for c in st_cols]],
        ["  Gross Margin (%)", *[fmt_pct(ws_is.cell(11, c).value) for c in st_cols]],
        ["SG&A Expenses (incl. SBC & Sourcing)", *[fmt_m(ws_is.cell(12, c).value) for c in st_cols]],
        ["  SG&A % of Revenue", *[fmt_pct(ws_is.cell(13, c).value) for c in st_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_is.cell(14, c).value) for c in st_cols]],
        ["Operating Income (GAAP EBIT)", *[fmt_m(ws_is.cell(18, c).value) for c in st_cols]],
        ["  GAAP EBIT Margin (%)", *[fmt_pct(ws_is.cell(19, c).value) for c in st_cols]],
        ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(35, c).value) for c in st_cols]],
        ["  GAAP EBITDA Margin (%)", *[fmt_pct(ws_is.cell(36, c).value) for c in st_cols]],
        ["Net Interest & Other Non-Op.", *[fmt_m(-(ws_is.cell(20, c).value + ws_is.cell(21, c).value + ws_is.cell(22, c).value + ws_is.cell(23, c).value)) for c in st_cols]],
        ["Income Tax Expense", *[fmt_m(ws_is.cell(25, c).value) for c in st_cols]],
        ["Net Income (GAAP)", *[fmt_m(ws_is.cell(27, c).value) for c in st_cols]],
        ["Diluted Shares (M)", *[f"{ws_is.cell(30, c).value:.2f}" for c in st_cols]],
        ["Diluted EPS (GAAP, $)", *[fmt_px(ws_is.cell(32, c).value) for c in st_cols]],
    ]
    add_styled_table(
        doc, st_hdrs, is_tbl_rows,
        title="Table 2 — Consolidated Income Statement (FY2023A–FY2031E, Base Case)",
        source="BURL FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Income Statement Tab [ASSUMPTION]. Full 11-column model in Excel workbook.",
        highlight_rows={0, 3, 8, 10, 14, 16},
        font_size=7.2,
    )

    add_h2(doc, "3.3 Cash Flow Inflection, Balance Sheet & Lease-Adjusted Credit Profile")
    add_chart(doc, "chart_12_capex_normalization_fcf_inflection.png", "Figure 12 — Cash Flow Catalyst: Peak CapEx Bulge & FY2027E–FY2031E FCF Inflection", "BURL Cash Flow Statement Tab [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_efficiency.png", "Figure 13 — Off-Price Working Capital Cycle: Stable DIO vs. DPO Days", "BURL Balance Sheet Tab [ASSUMPTION].")

    cf_tbl_rows = [
        ["Net Income (GAAP)", *[fmt_m(ws_cf.cell(6, c).value) for c in st_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_cf.cell(7, c).value) for c in st_cols]],
        ["Stock-Based Compensation", *[fmt_m(ws_cf.cell(8, c).value) for c in st_cols]],
        ["Cash Landlord Allowances", *[fmt_m(ws_cf.cell(11, c).value) for c in st_cols]],
        ["Working Capital & Other Operating", *[fmt_m(ws_cf.cell(17, c).value - ws_cf.cell(6, c).value - ws_cf.cell(7, c).value - ws_cf.cell(8, c).value - ws_cf.cell(11, c).value) for c in st_cols]],
        ["Cash from Operations (CFO)", *[fmt_m(ws_cf.cell(17, c).value) for c in st_cols]],
        ["Capital Expenditures (Gross PP&E)", *[fmt_m(ws_cf.cell(20, c).value) for c in st_cols]],
        ["Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf.cell(33, c).value) for c in st_cols]],
        ["  FCF Margin (% of Revenue)", *[fmt_pct(ws_cf.cell(34, c).value) for c in st_cols]],
        ["Net Debt Issuance / (Repayment)", *[fmt_m(ws_cf.cell(24, c).value + ws_cf.cell(25, c).value) for c in st_cols]],
        ["Share Repurchases (Treasury)", *[fmt_m(ws_cf.cell(26, c).value) for c in st_cols]],
        ["Ending Cash & Equivalents", *[fmt_m(ws_cf.cell(32, c).value) for c in st_cols]],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + st_hdrs[1:], cf_tbl_rows,
        title="Table 3 — Consolidated Cash Flow Statement Summary (FY2023A–FY2031E, Base Case)",
        source="BURL FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Cash Flow Statement Tab [ASSUMPTION].",
        highlight_rows={5, 7, 11},
        font_size=7.2,
    )

    bs_tbl_rows = [
        ["Cash & Cash Equivalents", *[fmt_m(ws_bs.cell(6, c).value) for c in st_cols]],
        ["Merchandise Inventories", *[fmt_m(ws_bs.cell(9, c).value) for c in st_cols]],
        ["Property & Equipment — Net", *[fmt_m(ws_bs.cell(13, c).value) for c in st_cols]],
        ["Operating Lease ROU Assets (ASC 842)", *[fmt_m(ws_bs.cell(14, c).value) for c in st_cols]],
        ["Total Assets", *[fmt_m(ws_bs.cell(19, c).value) for c in st_cols]],
        ["Accounts Payable", *[fmt_m(ws_bs.cell(24, c).value) for c in st_cols]],
        ["Total Gross Funded Debt", *[fmt_m(ws_bs.cell(46, c).value) for c in st_cols]],
        ["Total ASC 842 Operating Lease Liab.", *[fmt_m(ws_bs.cell(48, c).value) for c in st_cols]],
        ["Total Liabilities", *[fmt_m(ws_bs.cell(34, c).value) for c in st_cols]],
        ["Total Stockholders' Equity", *[fmt_m(ws_bs.cell(40, c).value) for c in st_cols]],
        ["Balance Check (Assets - L - E)", *[f"{ws_bs.cell(42, c).value:.2f}" for c in st_cols]],
        ["Net Funded Debt / GAAP EBITDA", *[fmt_x(ws_bs.cell(51, c).value) for c in st_cols]],
        ["Lease-Adj. Debt / GAAP EBITDAR", *[fmt_x(ws_bs.cell(52, c).value) for c in st_cols]],
    ]
    add_styled_table(
        doc, ["Balance Sheet & Credit ($M)"] + ["FY23A", "FY24A", "FY25A", "Q3 FY26", "FY26E", "FY27E", "FY28E", "FY31E"], bs_tbl_rows,
        title="Table 4 — Consolidated Balance Sheet & Lease-Adjusted Credit Metrics (FY2023A–FY2031E)",
        source="BURL FY2025 Form 10-K, Q3 FY2026 Form 10-Q (Oct 31, 2026), Balance Sheet Tab [ASSUMPTION].",
        highlight_rows={4, 6, 9, 10, 12},
        font_size=7.2,
    )

    add_chart(doc, "chart_15_balance_sheet_leverage_leases.png", "Figure 15 — Funded Debt vs. ASC 842 Operating Leases & De-Leveraging Trajectory", "BURL Balance Sheet Tab [ASSUMPTION].")
    add_chart(doc, "chart_16_debt_maturity_profile.png", "Figure 16 — Funded Debt Maturity Schedule (as of Oct 31, 2026; $942.6M Undrawn ABL)", "BURL FY2025 Form 10-K Note 5 & Q3 FY2026 Form 10-Q Note 4.")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis")
    add_para(
        doc,
        "All three scenarios are controlled by a single workbook switch (Scenarios!Case: 1=Bear, 2=Base, 3=Bull) and have been stress-tested through LibreOffice with exact 0.00 balance checks across every historical and forecast period. In the Bear Case ($197 blended target, -18.1%), persistent low-income inflation caps comps at +0.5%–1.5%, store expansion decelerates to 65–85/year (1,697 stores by FY31E), and GAAP EBIT margin stalls at 8.04%. In the Bull Case ($370 blended target, +53.8%), sustained middle-income trade-down lifts comps to +3.5%–4.5%, store count reaches 1,937 by FY31E, and GAAP EBIT margin expands to 12.68%—achieving Ross Stores operating parity.",
    )
    add_chart(doc, "chart_14_scenarios_revenue_ebit_comparison.png", "Figure 14 — Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories (FY2026E–FY2031E)", "BURL Scenarios Tab (Case 1 Bear / Case 2 Base / Case 3 Bull) [ASSUMPTION].")

    scen_tbl = [
        ["Bear Case (Case = 1)", "25%", "1,697", "+0.5%–1.5%", "$16,316M (5.3%)", "8.04%", "$1,075M", "$131.69", "$197.38 (-18.1%)"],
        ["Base Case (Case = 2)", "55%", "1,857", "+2.5%–3.0%", "$19,275M (8.6%)", "10.13%", "$1,635M", "$233.71", "$280.74 (+16.7%)"],
        ["Bull Case (Case = 3)", "20%", "1,937", "+3.5%–4.5%", "$21,618M (10.9%)", "12.68%", "$2,280M", "$348.62", "$369.88 (+53.8%)"],
        ["Prob.-Weighted EV", "100%", "—", "—", "8.2% CAGR", "10.11%", "—", "$231.18", "$277.73 (+15.5%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "FY31E Stores", "Comps", "FY31E Rev (5Y CAGR)", "FY31E EBIT %", "FY31E FCF", "DCF Perp", "Blended Target"],
        scen_tbl,
        title="Table 5 — Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value",
        source="BURL_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary Tabs, LibreOffice verified across Cases 1–3).",
        highlight_rows={1, 3},
        font_size=7.3,
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Valuation Analysis & 12-Month Target Price ($281.00 — BUY)")

    val_secs = extract_sections(VALUATION_MD)
    val_chart_map = {
        "3. WACC Build (Gross-Capitalization `E + D + P`)": ("chart_19_wacc_breakdown.png", "Figure 19 — Gross-Capitalization WACC Build (10.51%) & Beta Normalization Sensitivity", "BURL WACC & DCF Tabs (Rf=4.923% ^TNX 2026-11-30; Beta=1.34 Blume; Kd=5.70%)."),
        "4. Discounted Cash Flow (DCF) Valuation (`FY2027E–FY2031E`)": [
            ("chart_20_dcf_value_bridge_waterfall.png", "Figure 20 — Primary Perpetuity DCF Enterprise-to-Equity Value Waterfall", "BURL DCF Tab (Base Case, Ex-ASC 842 Leases; 63.966M diluted shares)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — Perpetuity DCF 5×5 Sensitivity Matrix (WACC × Terminal Growth g)", "BURL DCF Tab live SUMPRODUCT sensitivity matrix (Center = $233.71)."),
        ],
        "5. Comparable Company Analysis (11 Retail Peers — Funded EV Ex-ASC 842)": [
            ("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 22 — Retail Valuation Scatter: EBITDA Margin vs. Funded EV/EBITDA", "Comparable Companies Tab & Yahoo Finance (2026-11-30)."),
            ("chart_31_peer_multiples_comparison.png", "Figure 23 — Trading Multiples Benchmark: Pure Off-Price vs. Value & Dept. Stores", "Comparable Companies Tab & Yahoo Finance (2026-11-30)."),
        ],
        "6. Blended 12-Month Target Price & Scenario Cross-Check": ("chart_32_valuation_football_field.png", "Figure 24 — Master Valuation Football Field & 12-Month Target Reconciliation", "BURL Valuation Summary Tab (50% DCF / 50% Comps; Current $240.51; Target $281.00)."),
    }

    for k, body in val_secs.items():
        clean_k = re.sub(r"^\d+\.\s*", "", k).replace("`", "")
        add_h2(doc, f"4.{k.split('.')[0]} {clean_k}")
        render_md_section(doc, body)
        if k in val_chart_map:
            spec = val_chart_map[k]
            if isinstance(spec, list):
                for fn, cap, src in spec:
                    add_chart(doc, fn, cap, src)
            else:
                add_chart(doc, spec[0], spec[1], spec[2])

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Model Schedules (Category Mix & Store Economics)")

    # Disclosed Product Category Revenue Table (FY22A, FY24A, FY25A, FY26E, FY28E, FY31E)
    cat_cols = [2, 4, 5, 7, 9, 12]
    cat_hdr = ["Product Category ($M / % Mix)", "FY2022A", "FY2024A", "FY2025A", "FY2026E", "FY2028E", "FY2031E"]
    cat_rows = []
    for idx_cat, r_dol in enumerate(range(32, 38)):
        r_pct = 24 + idx_cat
        cname = ws_rev.cell(r_dol, 1).value.replace(" ($M)", "")
        cat_rows.append([cname, *[f"{fmt_m(ws_rev.cell(r_dol, c).value)} ({fmt_pct(ws_rev.cell(r_pct, c).value)})" for c in cat_cols]])
    cat_rows.append(["Total Consolidated Net Sales", *[fmt_m(ws_rev.cell(17, c).value) for c in cat_cols]])
    cat_rows.append(["Reconciliation Check ($M)", *[f"{ws_rev.cell(39, c).value:.2f}" for c in cat_cols]])
    add_styled_table(
        doc, cat_hdr, cat_rows,
        title="Table A1 — Net Sales by Disclosed Product Category (Reconciled 0.00 to Consolidated Net Sales)",
        source="BURL FY2023–FY2025 Form 10-Ks (Item 1 & Note 1) & Revenue Model Tab [ASSUMPTION].",
        highlight_rows={6, 7},
        font_size=7.4,
    )

    # Store Unit Economics Table
    ue_rows = [
        ["Ending Store Count", *[f"{int(round(ws_rev.cell(8, c).value)):,}" for c in cat_cols]],
        ["Net New Store Additions", *[f"+{int(round(ws_rev.cell(7, c).value))}" for c in cat_cols]],
        ["Ending Gross Sq Ft (M)", *[f"{ws_rev.cell(11, c).value:.1f}" for c in cat_cols]],
        ["Average Gross Store Size (k sq ft)", *[f"{ws_rev.cell(12, c).value:.1f}k" for c in cat_cols]],
        ["Ending Selling Sq Ft (M)", *[f"{ws_rev.cell(13, c).value:.1f}" for c in cat_cols]],
        ["Comparable Store Sales (%)", *[fmt_pct(ws_rev.cell(14, c).value) for c in cat_cols]],
        ["Avg Net Sales per Store ($M)", *[fmt_px(ws_rev.cell(20, c).value) for c in cat_cols]],
        ["Net Sales per Selling Sq Ft ($)", *[fmt_px(ws_rev.cell(21, c).value) for c in cat_cols]],
    ]
    add_styled_table(
        doc, ["Store Productivity Metric"] + cat_hdr[1:], ue_rows,
        title="Table A2 — Store Footprint & Space Productivity Roll-Forward (FY2022A–FY2031E)",
        source="BURL FY2023–FY2025 Form 10-Ks & Revenue Model Tab [ASSUMPTION].",
        highlight_rows={0, 7},
        font_size=7.4,
    )

    # Appendix B: Data Sources & References (Clickable External SEC EDGAR Hyperlinks)
    add_h1(doc, "Appendix B: Data Sources & Primary Filing References")
    sources = [
        ("Burlington Stores, Inc. — FY2025 Form 10-K (Ended January 31, 2026; Filed March 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1579298/000119312526116001/burl-20260131.htm"),
        ("Burlington Stores, Inc. — Q3 FY2026 Form 10-Q (Ended October 31, 2026; Filed November 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1579298/000119312526475713/burl-20261031.htm"),
        ("Burlington Stores, Inc. — Q3 FY2026 Earnings Release Form 8-K Exhibit 99.1 (Filed November 24, 2026)", "https://www.sec.gov/Archives/edgar/data/1579298/000119312526473122/burl-ex99_1.htm"),
        ("Burlington Stores, Inc. — 2026 Definitive Proxy Statement DEF 14A (Filed April 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1579298/000119312526140144/burl-20260402.htm"),
        ("Burlington Stores, Inc. — FY2024 Form 10-K (Ended February 1, 2025; Filed March 17, 2025)", "https://www.sec.gov/Archives/edgar/data/1579298/000095017025040472/burl-20250201.htm"),
        ("Burlington Stores, Inc. — FY2023 Form 10-K (Ended February 3, 2024; Filed March 15, 2024)", "https://www.sec.gov/Archives/edgar/data/1579298/000095017024032207/burl-20240203.htm"),
        ("SEC EDGAR XBRL Company Facts API — CIK 0001579298 (Retrieved November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001579298.json"),
        ("Yahoo Finance Market Data — BURL, ^GSPC, XRT, ^TNX & 11 Retail Peers (As of November 30, 2026)", "https://finance.yahoo.com/quote/BURL"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3.0)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved by a supervisory analyst or compliance officer and must NOT be distributed externally, emailed to clients, or relied upon to execute securities transactions.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report constitutes personalized investment advice, a recommendation or solicitation to buy, sell, or hold any security (including Burlington Stores, Inc., NYSE: BURL, or any peer issuer mentioned herein), or an offer of brokerage or advisory services.",
        "**Methodology, Assumptions & Unverified Data Disclosure:** All historical financials are extracted from primary SEC EDGAR filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified deterministically against SEC XBRL ground truth. All forward-looking operating projections, margin targets, market-sizing estimates, WACC parameters, and valuation multiples represent analyst estimates explicitly tagged [ASSUMPTION]; any metric unavailable from primary disclosures is marked [UNSOURCED]. Stock-Based Compensation is fully expensed in GAAP EBIT and DCF Unlevered Free Cash Flow; ASC 842 operating lease liabilities are excluded from financial debt across WACC, EV, DCF, and Comparable Companies to maintain strict apples-to-apples treatment with rent-expensed EBITDA.",
        "**Standardized Rating System:** Buy = expected 12-month total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Target prices and ratings reflect conditions as of November 30, 2026 and are subject to change without notice.",
    ]
    for dtxt in disclaimers:
        add_para(doc, dtxt, space_after=4.5, size=8.8)

    # Review Sign-Off Box
    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    s_hdrs = ["Lead Research Analyst", "Supervisory / Compliance Review", "Draft Staging Date"]
    s_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026 (2026-11-30)"]
    for ci in range(3):
        c0 = sign_tbl.rows[0].cells[ci]; shade_cell(c0, SUBHDR_HEX); set_cell_margins(c0, 40, 40, 60, 60)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(s_hdrs[ci]); r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = RGB_NAVY
        c1 = sign_tbl.rows[1].cells[ci]; shade_cell(c1, "FFFFFF"); set_cell_margins(c1, 50, 50, 60, 60)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p1.add_run(s_vals[ci]); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = RGB_RED if ci < 2 else RGB_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:,.1f} KB)")


if __name__ == "__main__":
    build_report()
