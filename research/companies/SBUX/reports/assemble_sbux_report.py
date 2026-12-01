#!/usr/bin/env python3
"""
Task 5: Assemble Institutional Initiating Coverage Report (.docx) for
Starbucks Corporation (NASDAQ: SBUX) — Report Date: 2026-11-30 (Market Close: 2026-11-27).

Features:
- Dense institutional Page 1 cover (DRAFT banner, INITIATING COVERAGE masthead, SELL Rating Box,
  [ANALYST NAME — REVIEW REQUIRED], 4 quantified ■ bullets, Figure 1 stock chart,
  FY2024A–FY2028E Financial Summary table extracted live from Excel).
- Table of Contents + dynamic Word PAGE/NUMPAGES footer.
- Full Task 1, Task 3, and Living Thesis prose parsed cleanly into native Word elements
  with clickable hyperlinks and ZERO raw markdown tokens (**, ##, `, |---|).
- Live audited tables extracted directly from SBUX_Financial_Model_2026-11-30.xlsx (data_only=True).
- ALL 23 verified 300 DPI PNG charts embedded cleanly at <= 5.80" width with captions & sources.
- Mandatory Appendices: Extended Model / Catalyst Calendar, Primary SEC Sources, Disclosures & Sign-Off.
"""

from __future__ import annotations

import re
from pathlib import Path
from openpyxl import load_workbook
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path(__file__).resolve().parents[4]
SBUX_DIR = REPO_ROOT / "research" / "companies" / "SBUX"
REPORTS_DIR = SBUX_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
MODELS_DIR = SBUX_DIR / "models"

RESEARCH_MD = REPORTS_DIR / "SBUX_Research_Document_2026-11-30.md"
VALUATION_MD = REPORTS_DIR / "SBUX_Valuation_Analysis_2026-11-30.md"
THESIS_MD = SBUX_DIR / "thesis.md"
MODEL_XLSX = MODELS_DIR / "SBUX_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REPORTS_DIR / "SBUX_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
ACCENT_HEX = "BDD7EE"
RED_BG_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
BLUE_LINK_RGB = RGBColor(0x05, 0x63, 0xC1)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=36, bottom=36, left=65, right=65):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def add_field(paragraph, field_name: str, font_size: float = 7.5, color=MUTED_RGB):
    """Insert a native Word dynamic field (e.g., PAGE, NUMPAGES)."""
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0):
    """Add a native clickable hyperlink run inside a Word paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_inline_formatted_runs(p, text: str, base_size: float = 9.2, base_color=DARK_RGB):
    """Parse markdown **bold**, *italic*, `code`, and [label](url) cleanly with ZERO raw markdown tokens."""
    # Remove backticks and escaped markdown characters
    text = text.replace("`", "").replace("\\$", "$")
    # Tokenize links, bold, italic
    token_re = re.compile(r'(\[[^\]]+\]\(https?://[^\)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].replace("**", "").replace("__", "")
            r = p.add_run(chunk)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lm = re.match(r'^\[([^\]]+)\]\((https?://[^\)]+)\)$', tok)
            if lm:
                add_hyperlink(p, lm.group(1), lm.group(2), font_size=base_size)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.bold = True
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.italic = True
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("__", "")
        r = p.add_run(tail)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_sec_heading(doc: Document, title: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    clean_t = title.replace("**", "").replace("`", "").strip()
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>'
        )
        pPr.append(pBdr)
        r = p.add_run(clean_t)
        r.font.name = "Calibri"
        r.font.size = Pt(12.5)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        r = p.add_run(clean_t)
        r.font.name = "Calibri"
        r.font.size = Pt(10.8)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        r = p.add_run(clean_t)
        r.font.name = "Calibri"
        r.font.size = Pt(9.8)
        r.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_last: bool = False,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    source_note: str | None = None,
):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=48, right=48)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = h.replace("`", "").replace("**", "").replace("*", "").replace("\\$", "$")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = (highlight_last and i == len(rows) - 1) or (highlight_rows is not None and i in highlight_rows)
        fill = ACCENT_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=28, bottom=28, left=48, right=48)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "").replace("\\$", "$")
            is_bold = is_hl or (clean_v.startswith("**") and clean_v.endswith("**"))
            # Strip markdown links inside table cells cleanly to label
            clean_v = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', clean_v)
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        r = sp.add_run(source_note)
        r.font.name = "Calibri"
        r.font.size = Pt(7.5)
        r.italic = True
        r.font.color.rgb = MUTED_RGB
    return tbl


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.75):
    path = CHARTS_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing chart: {path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width_in))

    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(0)
    cp.paragraph_format.space_after = Pt(6)
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(8.1)
    cr.italic = True
    cr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    lines = md_path.read_text().splitlines()
    sections: dict[str, list[str]] = {}
    cur_title = "_HEADER_"
    sections[cur_title] = []
    for ln in lines:
        if ln.startswith("## "):
            cur_title = ln[3:].strip()
            sections[cur_title] = []
        else:
            sections[cur_title].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], body_size: float = 9.1):
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].rstrip()
        if not ln or ln.strip() == "---" or ln.strip().startswith(">"):
            # Handle blockquotes cleanly as italicized callouts
            if ln.strip().startswith(">"):
                qtxt = ln.strip().lstrip(">").strip()
                if qtxt:
                    p = doc.add_paragraph()
                    p.paragraph_format.left_indent = Inches(0.20)
                    p.paragraph_format.space_before = Pt(2)
                    p.paragraph_format.space_after = Pt(3)
                    add_inline_formatted_runs(p, qtxt, base_size=body_size - 0.4, base_color=MUTED_RGB)
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            add_sec_heading(doc, ln[5:].strip(), level=3)
            i += 1
            continue
        if ln.strip().startswith("|") and i + 1 < n and re.match(r"^\s*\|[\s:\-\|]+\|\s*$", lines[i + 1]):
            hdrs = [c.strip() for c in ln.strip().strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cells) < len(hdrs):
                    cells.append("")
                trows.append(cells[:len(hdrs)])
                i += 1
            fsize = 7.4 if len(hdrs) >= 7 else 7.9
            add_styled_table(doc, hdrs, trows, font_size=fsize)
            continue
        m_bul = re.match(r"^\s*[-*•]\s+(.*)$", ln)
        m_num = re.match(r"^\s*(\d+\.)\s+(.*)$", ln)
        if m_bul or m_num:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.08
            prefix = "•  " if m_bul else f"{m_num.group(1)} "
            r0 = p.add_run(prefix)
            r0.font.name = "Calibri"
            r0.font.size = Pt(body_size)
            r0.bold = True
            r0.font.color.rgb = NAVY_RGB
            add_inline_formatted_runs(p, m_bul.group(1) if m_bul else m_num.group(2), base_size=body_size)
            i += 1
            continue
        buf = [ln.strip()]
        i += 1
        while i < n:
            nxt = lines[i].rstrip()
            if (
                not nxt
                or nxt.startswith("#")
                or nxt.strip().startswith("|")
                or nxt.strip().startswith(">")
                or nxt.strip() == "---"
                or re.match(r"^\s*([-*•]|\d+\.)\s+", nxt)
            ):
                break
            buf.append(nxt.strip())
            i += 1
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        add_inline_formatted_runs(p, " ".join(buf), base_size=body_size)


def load_model_tables() -> dict:
    """Extract live audited financial tables directly from SBUX_Financial_Model_2026-11-30.xlsx."""
    wb = load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_val = wb["Valuation Summary"]

    # Columns B..K correspond to FY2022A..FY2031E (indices 2..11)
    yr_cols = {ws_is.cell(4, c).value: c for c in range(2, 12)}

    def get_row(ws, row_idx: int) -> dict[str, float]:
        out = {}
        for y, c in yr_cols.items():
            v = ws.cell(row_idx, c).value
            out[y] = float(v) if isinstance(v, (int, float)) else 0.0
        return out

    data = {
        "rev": {
            "na": get_row(ws_rev, 6),
            "intl": get_row(ws_rev, 10),
            "ch": get_row(ws_rev, 14),
            "corp": get_row(ws_rev, 16),
            "total": get_row(ws_rev, 17),
            "growth": get_row(ws_rev, 18),
            "co_op": get_row(ws_rev, 21),
            "lic": get_row(ws_rev, 22),
            "other": get_row(ws_rev, 23),
            "stores_na": get_row(ws_rev, 44),
            "stores_intl": get_row(ws_rev, 47),
            "stores_tot": get_row(ws_rev, 48),
            "na_sss": get_row(ws_rev, 52),
        },
        "is": {
            "rev": get_row(ws_is, 9),
            "opex": get_row(ws_is, 20),
            "eq_inc": get_row(ws_is, 21),
            "ebit": get_row(ws_is, 23),
            "ebit_m": get_row(ws_is, 24),
            "div_gain": get_row(ws_is, 25),
            "int_inc": get_row(ws_is, 26),
            "int_exp": get_row(ws_is, 27),
            "ebt": get_row(ws_is, 28),
            "tax": get_row(ws_is, 29),
            "ni": get_row(ws_is, 33),
            "sh_dil": get_row(ws_is, 37),
            "eps_dil": get_row(ws_is, 39),
            "dps": get_row(ws_is, 40),
            "da": get_row(ws_is, 43),
            "ebitda": get_row(ws_is, 44),
            "ebitda_m": get_row(ws_is, 45),
            "sbc": get_row(ws_is, 46),
            "ng_ebit": get_row(ws_is, 48),
            "ng_ebit_m": get_row(ws_is, 49),
            "ng_eps": get_row(ws_is, 50),
        },
        "cf": {
            "cfo": get_row(ws_cf, 25),
            "capex": get_row(ws_cf, 28),
            "fcf": get_row(ws_cf, 35),
            "fcf_m": get_row(ws_cf, 36),
            "div": get_row(ws_cf, 42),
            "buyback": get_row(ws_cf, 43),
            "tie_chk": get_row(ws_cf, 52),
        },
        "bs": {
            "cash": get_row(ws_bs, 6),
            "cash_sti": get_row(ws_bs, 53),
            "svc_float": get_row(ws_bs, 29),
            "nestle_def": get_row(ws_bs, 36),
            "gross_debt": get_row(ws_bs, 52),
            "net_debt": get_row(ws_bs, 54),
            "op_leases": get_row(ws_bs, 55),
            "eq": get_row(ws_bs, 46),
            "gross_lev": get_row(ws_bs, 56),
            "net_lev": get_row(ws_bs, 57),
            "bs_chk": get_row(ws_bs, 50),
        },
        "market": {
            "price": float(ws_val.cell(12, 3).value),
            "ev": float(ws_dcf.cell(19, 3).value),
            "mkt_cap": float(ws_dcf.cell(13, 3).value),
            "target": float(ws_val.cell(13, 3).value),
            "raw_blended": float(ws_val.cell(9, 3).value),
        },
    }
    return data


def build_report():
    M = load_model_tables()
    t1 = parse_md_sections(RESEARCH_MD)
    t3 = parse_md_sections(VALUATION_MD)
    th = parse_md_sections(THESIS_MD)

    doc = Document()

    # Dense institutional page setup: 0.65" L/R, 0.55" T/B (7.2" printable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.52)
        sec.bottom_margin = Inches(0.52)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run(
            "STARBUCKS CORPORATION (NASDAQ: SBUX)  |  INITIATING COVERAGE  |  SELL — PT $70.00  |  DRAFT — INTERNAL REVIEW ONLY"
        )
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.4)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (pages 2+) with dynamic PAGE / NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run(
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Nov 30, 2026  |  Page "
        )
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.4)
        fr1.italic = True
        fr1.font.color.rgb = MUTED_RGB
        add_field(fp, "PAGE", font_size=7.4, color=MUTED_RGB)
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.4)
        fr2.italic = True
        fr2.font.color.rgb = MUTED_RGB
        add_field(fp, "NUMPAGES", font_size=7.4, color=MUTED_RGB)

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_p1 = fp1.add_run(
            "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]"
        )
        fr_p1.font.name = "Calibri"
        fr_p1.font.size = Pt(7.4)
        fr_p1.bold = True
        fr_p1.font.color.rgb = RED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER SHEET
    # =========================================================================
    ban = doc.add_table(rows=1, cols=1)
    ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = ban.cell(0, 0)
    c0.width = Inches(7.20)
    set_cell_shading(c0, RED_BG_HEX)
    set_cell_margins(c0, top=26, bottom=26, left=80, right=80)
    bp = c0.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.4)
    br.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead + Rating Box
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width = Inches(4.70)
    c_right.width = Inches(2.50)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, SUB_HEX)
    set_cell_margins(c_left, top=65, bottom=65, left=95, right=75)
    set_cell_margins(c_right, top=50, bottom=50, left=85, right=85)

    p_l = c_left.paragraphs[0]
    p_l.paragraph_format.space_before = Pt(0)
    p_l.paragraph_format.space_after = Pt(2)
    r1 = p_l.add_run("INITIATING COVERAGE  |  CONSUMER DISCRETIONARY — GLOBAL QSR\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.2); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p_l.add_run("Starbucks Corporation (NASDAQ: SBUX)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = p_l.add_run("Back to Starbucks Turnaround Is Real — But the Market Already Priced Beyond Perfection\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.8); r3.italic = True; r3.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)
    r4 = p_l.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  [ANALYST NAME — REVIEW REQUIRED]")
    r4.font.name = "Calibri"; r4.font.size = Pt(7.3); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_r = c_right.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_r.paragraph_format.space_before = Pt(0)
    p_r.paragraph_format.space_after = Pt(0)
    p_r.paragraph_format.line_spacing = 1.05
    for lbl, val, is_big, is_red in [
        ("RATING: ", "SELL\n", True, True),
        ("12M Target Price: ", "$70.00 (-35.7%)\n", True, True),
        ("Current Price: ", "$108.80 (Nov 27 Close)\n", False, False),
        ("52-Week Range: ", "$81.97 – $111.50\n", False, False),
        ("Market Cap / EV: ", "$124.98B / $134.40B\n", False, False),
        ("Div Yield / 12M TSR: ", "2.3% ($2.52) / -33.3%", False, False),
    ]:
        rl = p_r.add_run(lbl)
        rl.font.name = "Calibri"; rl.font.size = Pt(8.2 if not is_big else 9.2); rl.bold = True; rl.font.color.rgb = NAVY_RGB
        rv = p_r.add_run(val)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2 if not is_big else 10.0); rv.bold = is_big
        rv.font.color.rgb = RED_RGB if is_red else DARK_RGB

    # Key Thesis Bullets (4 crisp quantified ■ bullets)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(4)
    p_th.paragraph_format.space_after = Pt(1.5)
    rth = p_th.add_run("INVESTMENT SUMMARY")
    rth.font.name = "Calibri"; rth.font.size = Pt(9.1); rth.bold = True; rth.font.color.rgb = NAVY_RGB

    bullets = [
        "**Initiate at SELL with a $70.00 12-Month Price Target (-35.7% Price Return; -33.3% TSR):** Blending 50% DCF Perpetuity Growth ($55.89 at 9.35% WACC, 2.75% g, EOY), 25% DCF Exit Multiple ($91.58 at 16.0x FY31E EBITDA), and 25% Global QSR Comps ($76.78 at 16.0x NTM EV/EBITDA and 22.8x NTM P/E) yields $70.03 (rounded $70.00). Even our Bull Case ($104.58) sits below today's $108.80 close.",
        "**Operational Turnaround & China De-Risking Are Genuine Achievements:** CEO Brian Niccol's 'Back to Starbucks' reset delivered +6.6% FY2026A North America comps (+3.6% transactions), record 36.0M U.S. active Rewards members, and the March 30, 2026 Boyu Capital China JV ($2,544.2M net cash proceeds; 68% global licensed store mix; $2,815.9M debt retired to $13.28B gross debt).",
        "**Valuation Already Discounts Unprecedented Multi-Year Perfection:** At $108.80 (20.7x FY27E EV/EBITDA; 34.7x FY27E Non-GAAP P/E), SBUX trades at a +29% EV/EBITDA and +52% P/E premium to global QSR peers—higher than 95%-franchised McDonald's (16.6x / 20.7x)—despite structurally higher company-operated labor intensity (55.0% of co-op sales) and arabica coffee volatility.",
        "**Elevated 10Y Treasury Yields (4.94%) & Normalized Comps Limit Multiple Support:** With FY2027E NA comps moderating to ~+4.0% as Q4 FY2026 store-closure transfer tailwinds (~200 bps) lap and full-year China deconsolidation holding FY27E revenue at $37.68B (-0.6% YoY), we see sharp multiple compression toward 16x–17x EBITDA / 22x–24x P/E.",
    ]
    for b in bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.17)
        pb.paragraph_format.first_line_indent = Inches(-0.13)
        pb.paragraph_format.space_before = Pt(0.6)
        pb.paragraph_format.space_after = Pt(1.5)
        pb.paragraph_format.line_spacing = 1.03
        rb = pb.add_run("■  ")
        rb.font.name = "Calibri"; rb.font.size = Pt(7.9); rb.font.color.rgb = NAVY_RGB
        add_inline_formatted_runs(pb, b, base_size=8.0)

    # Compact Figure 1 Stock Chart on Page 1
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1: SBUX 24-Month Share Price vs. 12M Target ($70.00, SELL) & Relative Performance vs. SPY / XLY (Source: Yahoo Finance, Nov 27, 2026).",
        width_in=4.15,
    )

    # Page 1 Financial Summary Table (FY2024A–FY2028E live from Excel)
    fin_yrs = ["FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    cur_ev = M["market"]["ev"]
    cur_px = M["market"]["price"]
    p1_rows = [
        ["Total Net Revenues ($M)"] + [f"${M['is']['rev'][y]:,.1f}" for y in fin_yrs],
        ["YoY Revenue Growth (%)"] + [f"{M['rev']['growth'][y]*100:+.1f}%" for y in fin_yrs],
        ["GAAP Operating Income ($M)"] + [f"${M['is']['ebit'][y]:,.1f}" for y in fin_yrs],
        ["GAAP / Non-GAAP EBIT Margin"] + [f"{M['is']['ebit_m'][y]*100:.1f}% / {M['is']['ng_ebit_m'][y]*100:.1f}%" for y in fin_yrs],
        ["GAAP EBITDA ($M, SBC Exp.)"] + [f"${M['is']['ebitda'][y]:,.1f}" for y in fin_yrs],
        ["GAAP Diluted EPS ($)"] + [f"${M['is']['eps_dil'][y]:.2f}" for y in fin_yrs],
        ["Non-GAAP Diluted EPS ($)"] + [f"${M['is']['ng_eps'][y]:.2f}" for y in fin_yrs],
        ["Levered Free Cash Flow ($M)"] + [f"${M['cf']['fcf'][y]:,.1f}" for y in fin_yrs],
        ["EV/EBITDA | Non-GAAP P/E"] + [f"{cur_ev/M['is']['ebitda'][y]:.1f}x | {cur_px/M['is']['ng_eps'][y]:.1f}x" for y in fin_yrs],
    ]
    add_styled_table(
        doc,
        ["Key Financial & Valuation Summary"] + fin_yrs,
        p1_rows,
        col_widths=[2.45, 0.95, 0.95, 0.95, 0.95, 0.95],
        highlight_rows={5, 6, 8},
        font_size=7.3,
        source_note="Source: SBUX FY2026 10-K (filed 2026-11-12), Q4 FY2026 8-K, & Audited Model (FY27E–FY28E [ASSUMPTION]). Multiples at $108.80 close & $134,398.6M EV (excl. ASC 842 leases).",
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE INVESTMENT THESIS
    # =========================================================================
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_rows = [
        ["Section 1", "Executive Investment Thesis, Pillars & Falsification Criteria", "Investment Thesis"],
        ["Section 2", "Company Overview & Three-Segment Business Model", "Company 101"],
        ["Section 3", "Company History & Strategic Evolution (1971–2026)", "Company 101"],
        ["Section 4", "Management Team, CEO Brian Niccol & Corporate Governance", "Leadership & Governance"],
        ["Section 5", "Products, Menu Simplification, Siren System & Rewards Ecosystem", "Products & Tech"],
        ["Section 6", "Customers, Unit Economics & Go-to-Market Strategy", "Commercial Engine"],
        ["Section 7", "Global & U.S. Specialty Coffee & QSR Industry Overview", "Industry Analysis"],
        ["Section 8", "Competitive Landscape & Economic Moat Benchmarking", "Competitive Positioning"],
        ["Section 9", "Market Opportunity (Global TAM / SAM / SOM)", "Market Sizing"],
        ["Section 10", "Financial Analysis & 5-Year Projections (FY2022A–FY2031E)", "Financial Model"],
        ["Section 11", "Capital Structure, Negative Equity, Gift Card Float & Leases", "Balance Sheet & CF"],
        ["Section 12", "Bear / Base / Bull Scenario Analysis", "Scenarios"],
        ["Section 13", "Multi-Methodology Valuation (WACC, DCF, Sensitivities & Comps)", "Valuation Analysis"],
        ["Section 14", "Comprehensive Risk Assessment & Stop-Loss Triggers", "Risk Matrix"],
        ["Appendix A", "Upcoming Catalyst Calendar & Extended Operating Metrics", "Monitoring"],
        ["Appendix B", "Primary SEC EDGAR Filings, Data Sources & References", "Provenance"],
        ["Appendix C", "Mandatory Disclosures, Rating Definitions & Analyst Sign-Off", "Compliance"],
    ]
    add_styled_table(doc, ["Section", "Report Contents", "Category"], toc_rows, col_widths=[1.00, 4.65, 1.55], font_size=8.2)

    # =========================================================================
    # SECTION 1: EXECUTIVE INVESTMENT THESIS (FROM thesis.md)
    # =========================================================================
    add_sec_heading(doc, "1. EXECUTIVE INVESTMENT THESIS, PILLARS & DEBATES", level=1)
    for k in ["1. Core Investment Thesis", "2. Key Thesis Pillars & Falsification Criteria", "3. Thesis Scorecard"]:
        if k in th:
            add_sec_heading(doc, k, level=2)
            render_md_lines(doc, th[k], body_size=9.0)

    # =========================================================================
    # SECTIONS 2–9: COMPANY 101, INDUSTRY, COMPETITION & TAM (VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    t1_mapping = [
        ("1. COMPANY OVERVIEW", "2. COMPANY OVERVIEW & THREE-SEGMENT BUSINESS MODEL", [
            ("chart_06_global_store_portfolio.png", "Figure 6: Global Coffeehouse Portfolio Expansion & Shift to 68%+ Licensed Mix Post-China JV (FY2022A–FY2031E)."),
            ("chart_09_segment_operating_margins.png", "Figure 9: Reportable Segment GAAP Operating Margins — North America, International & Channel Development (FY2024A–FY2026A)."),
        ]),
        ("2. COMPANY HISTORY", "3. COMPANY HISTORY & STRATEGIC EVOLUTION (1971–2026)", [
            ("chart_07_comparable_sales_trend.png", "Figure 7: Historical & Projected North America & Global Comparable Coffeehouse Sales Growth (FY2022A–FY2031E)."),
        ]),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "4. MANAGEMENT TEAM, CEO BRIAN NICCOL & CORPORATE GOVERNANCE", []),
        ("4. PRODUCTS & SERVICES", "5. PRODUCTS, MENU ARCHITECTURE & SIREN SYSTEM TECHNOLOGY", [
            ("chart_05_revenue_by_product_type.png", "Figure 5: Consolidated Net Revenues by Product Type — Beverage, Food & Other (10-K Note 17; FY2022A–FY2031E)."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET", "6. CUSTOMERS, REWARDS ECOSYSTEM & GO-TO-MARKET STRATEGY", [
            ("chart_08_na_auv_and_rewards.png", "Figure 8: North America Implied Co-Op Average Unit Volume ($M) & U.S. 90-Day Active Starbucks Rewards Members (M)."),
        ]),
        ("6. INDUSTRY OVERVIEW", "7. GLOBAL & U.S. SPECIALTY COFFEE & QSR INDUSTRY OVERVIEW", []),
        ("7. COMPETITIVE LANDSCAPE", "8. COMPETITIVE LANDSCAPE & ECONOMIC MOAT BENCHMARKING", [
            ("chart_16_competitive_positioning_matrix.png", "Figure 16: Global QSR & Specialty Beverage Competitive Positioning — LTM Revenue Growth vs. EBITDA Margin."),
        ]),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "9. MARKET OPPORTUNITY (GLOBAL TAM / SAM / SOM)", [
            ("chart_15_tam_sam_som_breakdown.png", "Figure 15: Global Away-From-Home Coffee & QSR TAM / SAM / SOM Funnel to SBUX Consolidated Revenue."),
        ]),
    ]
    for src_key, heading, charts in t1_mapping:
        add_sec_heading(doc, heading, level=1)
        if src_key in t1:
            render_md_lines(doc, t1[src_key], body_size=9.0)
        for cfile, ccap in charts:
            add_chart(doc, cfile, ccap, width_in=5.75)

    # =========================================================================
    # SECTION 10: FINANCIAL ANALYSIS & 5-YEAR PROJECTIONS (LIVE EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "10. FINANCIAL ANALYSIS & 5-YEAR PROJECTIONS (FY2022A–FY2031E)", level=1)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "Our integrated 9-tab 3-statement financial model (1,635 live formulas, zero formula errors, Balance Sheet Check = 0.00 across all 10 years in Bear, Base, and Bull) models Starbucks through a structural post-China-JV reset in FY2027E followed by disciplined multi-year margin expansion [ASSUMPTION]. Consolidated revenue dips -0.6% YoY in FY2027E to $37,679.3M (reflecting full-year deconsolidation of 7,991 China company-operated stores partially offset by +4.0% North America comps and the 53rd fiscal week) before compounding at a +4.1% 5-year CAGR to $46,365.8M by FY2031E. Operating leverage across coffeehouse labor (stepping down from 55.0% of co-op revenue in FY2027E to 52.8% by FY2031E as Green Apron Service staffing matures), lower restructuring charges ($144M in H1 FY27E per Note 18, $0 thereafter), and corporate G&A discipline (6.0% to 5.4% of revenue) drive GAAP EBIT margin recovery of +695 bps from 9.7% in FY2026A to 16.7% by FY2031E—with Stock-Based Compensation (~1.0% of revenue) strictly expensed throughout GAAP EBIT, GAAP EBITDA, and DCF UFCF."
    )

    IS_COLS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2031E"]
    IS_HDR = ["Consolidated Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY31E"]
    is_rows = [
        ["North America Segment Revenue"] + [f"{M['rev']['na'][y]:,.1f}" for y in IS_COLS],
        ["International Segment Revenue"] + [f"{M['rev']['intl'][y]:,.1f}" for y in IS_COLS],
        ["Channel Development & Corporate"] + [f"{M['rev']['ch'][y] + M['rev']['corp'][y]:,.1f}" for y in IS_COLS],
        ["Total Consolidated Net Revenues"] + [f"{M['is']['rev'][y]:,.1f}" for y in IS_COLS],
        ["YoY Consolidated Revenue Growth (%)"] + [f"{M['rev']['growth'][y]*100:+.1f}%" for y in IS_COLS],
        ["Total Operating Expenses (GAAP)"] + [f"{M['is']['opex'][y]:,.1f}" for y in IS_COLS],
        ["Income from Equity Investees"] + [f"{M['is']['eq_inc'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Operating Income (EBIT)"] + [f"{M['is']['ebit'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Operating Margin (%)"] + [f"{M['is']['ebit_m'][y]*100:.1f}%" for y in IS_COLS],
        ["Non-GAAP Operating Income"] + [f"{M['is']['ng_ebit'][y]:,.1f}" for y in IS_COLS],
        ["Non-GAAP Operating Margin (%)"] + [f"{M['is']['ng_ebit_m'][y]*100:.1f}%" for y in IS_COLS],
        ["GAAP EBITDA (SBC Expensed)"] + [f"{M['is']['ebitda'][y]:,.1f}" for y in IS_COLS],
        ["GAAP EBITDA Margin (%)"] + [f"{M['is']['ebitda_m'][y]*100:.1f}%" for y in IS_COLS],
        ["Net Gain on Divestiture (China JV)"] + [f"{M['is']['div_gain'][y]:,.1f}" for y in IS_COLS],
        ["Net Interest Expense"] + [f"{M['is']['int_exp'][y] + M['is']['int_inc'][y]:,.1f}" for y in IS_COLS],
        ["Earnings Before Income Taxes (EBT)"] + [f"{M['is']['ebt'][y]:,.1f}" for y in IS_COLS],
        ["Income Tax Expense"] + [f"{M['is']['tax'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Net Earnings Attributable to SBUX"] + [f"{M['is']['ni'][y]:,.1f}" for y in IS_COLS],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{M['is']['sh_dil'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Diluted EPS ($)"] + [f"${M['is']['eps_dil'][y]:.2f}" for y in IS_COLS],
        ["Non-GAAP Diluted EPS ($)"] + [f"${M['is']['ng_eps'][y]:.2f}" for y in IS_COLS],
    ]
    add_styled_table(
        doc,
        IS_HDR,
        is_rows,
        col_widths=[1.88] + [0.591] * 9,
        highlight_rows={3, 7, 11, 17, 19, 20},
        font_size=6.8,
        source_note="Source: SBUX FY2024–FY2026 Form 10-K filings (SEC CIK 0000829224) & Audited Financial Model (Base Case; FY27E–FY31E [ASSUMPTION]). SBC strictly expensed in GAAP EBIT and EBITDA.",
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2: Consolidated Net Revenues ($M) & YoY Growth Rate (FY2022A–FY2031E Base Case).", width_in=5.75)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 (CORE): Consolidated Net Revenues by Reportable Operating Segment (FY2022A–FY2031E).", width_in=5.75)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 (CORE): Geographic Revenue Mix — United States, China & Other Countries (10-K Note 17 Basis).", width_in=5.75)
    add_chart(doc, "chart_10_gross_and_store_margins.png", "Figure 10: Consolidated Gross Margin (Ex-D&A) & Company-Operated Store-Level Contribution Margin.", width_in=5.75)
    add_chart(doc, "chart_11_ebit_and_ebitda_margins.png", "Figure 11: GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margin Recovery Path (FY2022A–FY2031E).", width_in=5.75)

    # =========================================================================
    # SECTION 11: CAPITAL STRUCTURE, NEGATIVE EQUITY, GIFT CARD FLOAT & LEASES
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "11. CAPITAL STRUCTURE, NEGATIVE EQUITY, GIFT CARD FLOAT & CASH FLOW", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "Starbucks operates with a distinctive capital structure featuring three critical accounting mechanics modeled explicitly on our Balance Sheet: (1) Negative Shareholders' Equity (-$7,669.1M at FY2026A) resulting from cumulative historical share repurchases and dividends rather than operating insolvency; (2) Stored Value Card (Gift Card) & Loyalty Deferred Revenue Float of $1,758.4M (plus $5,582.6M non-current Nestlé Global Coffee Alliance prepaid royalty deferred revenue), creating a durable zero-cost negative working-capital tailwind; and (3) $9,136.7M of ASC 842 Operating Lease Liabilities ($1,344.3M current + $7,792.4M non-current), which are explicitly excluded from financial debt in our Enterprise Value bridge ($13,276.9M gross financial debt, $9,412.7M net financial debt) to maintain strict numerator-denominator consistency with GAAP rent expense already deducted inside EBITDA and EBIT. Following $2,815.9M of FY2026 debt retirement funded by China JV proceeds, Gross Financial Debt / GAAP EBITDA declines from 2.5x in FY2026A to 1.4x by FY2031E [ASSUMPTION] even as annual share repurchases resume at $1.0B in FY2027E and scale to $2.0B by FY2031E."
    )

    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [f"{M['cf']['cfo'][y]:,.1f}" for y in IS_COLS],
        ["Capital Expenditures (CapEx)"] + [f"{M['cf']['capex'][y]:,.1f}" for y in IS_COLS],
        ["Levered Free Cash Flow (= CFO - CapEx)"] + [f"{M['cf']['fcf'][y]:,.1f}" for y in IS_COLS],
        ["Levered FCF Margin (% of Revenue)"] + [f"{M['cf']['fcf_m'][y]*100:.1f}%" for y in IS_COLS],
        ["Cash Dividends Paid"] + [f"{M['cf']['div'][y]:,.1f}" for y in IS_COLS],
        ["Common Share Repurchases"] + [f"{M['cf']['buyback'][y]:,.1f}" for y in IS_COLS],
        ["Cash & Short-Term Investments"] + [f"{M['bs']['cash_sti'][y]:,.1f}" for y in IS_COLS],
        ["Stored Value Card & Deferred Rev (Curr.)"] + [f"{M['bs']['svc_float'][y]:,.1f}" for y in IS_COLS],
        ["Nestlé Non-Current Deferred Revenue"] + [f"{M['bs']['nestle_def'][y]:,.1f}" for y in IS_COLS],
        ["Gross Financial Debt (Excl. Op. Leases)"] + [f"{M['bs']['gross_debt'][y]:,.1f}" for y in IS_COLS],
        ["Net Financial Debt (Excl. Op. Leases)"] + [f"{M['bs']['net_debt'][y]:,.1f}" for y in IS_COLS],
        ["ASC 842 Operating Lease Liabilities"] + [f"{M['bs']['op_leases'][y]:,.1f}" for y in IS_COLS],
        ["Shareholders' Deficit (Attributable)"] + [f"{M['bs']['eq'][y]:,.1f}" for y in IS_COLS],
        ["Gross Financial Debt / GAAP EBITDA (x)"] + [f"{M['bs']['gross_lev'][y]:.1f}x" for y in IS_COLS],
        ["Balance Sheet Check (A - L - E = 0.00)"] + [f"{M['bs']['bs_chk'][y]:.2f}" for y in IS_COLS],
        ["Cash Flow Tie-Out Check (= 0.00)"] + [f"{M['cf']['tie_chk'][y]:.2f}" for y in IS_COLS],
    ]
    add_styled_table(
        doc,
        ["Cash Flow & Balance Sheet Summary ($M)"] + IS_HDR[1:],
        cf_bs_rows,
        col_widths=[1.88] + [0.591] * 9,
        highlight_rows={2, 9, 13, 14, 15},
        font_size=6.8,
        source_note="Source: SBUX FY2024–FY2026 Form 10-K filings & Audited Financial Model. Balance Sheet Check = 0.00 and Cash Tie-Out = 0.00 across all 10 years in Bear, Base, and Bull.",
    )

    add_chart(doc, "chart_12_free_cash_flow_and_capex.png", "Figure 12: Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow Margin (FY2022A–FY2031E).", width_in=5.75)
    add_chart(doc, "chart_13_capital_allocation_and_leverage.png", "Figure 13: Capital Returns (Dividends & Resumed Buybacks) vs. Gross Financial Debt / EBITDA Deleveraging.", width_in=5.75)
    add_chart(doc, "chart_17_debt_maturity_schedule.png", "Figure 17: Senior Unsecured Note Maturity Wall ($13,276.9M Gross Carrying Debt; FY2026 Form 10-K Note 9).", width_in=5.75)
    add_chart(doc, "chart_18_stored_value_card_float.png", "Figure 18: Stored Value Card Deferred Revenue Float ($1.76B) & Nestlé Prepaid Royalty Liability ($5.58B).", width_in=5.75)

    # =========================================================================
    # SECTION 12: BEAR / BASE / BULL SCENARIO ANALYSIS
    # =========================================================================
    add_sec_heading(doc, "12. BEAR / BASE / BULL SCENARIO ANALYSIS", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "A unified scenario selector (Scenarios!B4: 1=Bear, 2=Base, 3=Bull) dynamically drives North America comps, store openings, labor and commodity cost ratios, CapEx, capital returns, and terminal valuation parameters across all nine tabs via live CHOOSE formulas. In our Bear Case (20% probability, $40.90 blended fair value, -62.4% downside), U.S. comps fade to +1.5% as competition from Dutch Bros and value-seeking consumers intensifies, holding 5-year revenue CAGR to +1.0% and FY2031E GAAP EBIT margin to 12.5%. In our Base Case (60% probability, $70.03 blended fair value, -35.7% downside), Back to Starbucks executes cleanly on guidance, compounding 5-year revenue at +4.1% while expanding GAAP EBIT margin to 16.7% and GAAP EPS to $5.01 by FY2031E. Even in our Bull Case (20% probability, $104.58 blended fair value, -3.9% downside)—assuming +4.8%–+5.2% NA comps, +6.0% 5-year revenue CAGR, 20.4% FY2031E GAAP EBIT margin, 3.25% perpetuity growth, and 18.5x exit EBITDA—intrinsic value still fails to clear today's $108.80 share price."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png", "Figure 14: Bear, Base & Bull FY2031E Revenue ($M), GAAP EBIT Margin (%) & Blended Implied Share Price.", width_in=5.75)

    # =========================================================================
    # SECTION 13: MULTI-METHODOLOGY VALUATION (TASK 3 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "13. VALUATION ANALYSIS: WACC, DCF, SENSITIVITIES & TRADING COMPS", level=1)

    t3_order = [
        ("1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION", []),
        ("2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", []),
        ("3. DISCOUNTED CASH FLOW (DCF) VALUATION & SENSITIVITIES", [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 (CORE): DCF Perpetuity Growth 5x5 Sensitivity Matrix — WACC vs. Terminal Growth Rate (Base Center = $55.89)."),
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 29: DCF Perpetuity Enterprise-to-Equity Value Bridge Waterfall ($73.62B EV -> $64.20B Equity -> $55.89/sh)."),
        ]),
        ("4. COMPARABLE COMPANY ANALYSIS (GLOBAL QSR & SPECIALTY BEVERAGE)", [
            ("chart_30_comps_ebitda_margin_vs_multiple.png", "Figure 30: Global QSR & Specialty Beverage Comps — LTM EBITDA Margin vs. NTM EV/EBITDA Regression."),
            ("chart_31_peer_valuation_multiples_bar.png", "Figure 31: Global QSR Peer Group NTM EV/EBITDA and NTM P/E Benchmarking (SBUX vs. 10-Peer Median)."),
        ]),
        ("5. BLENDED VALUATION RECONCILIATION & SCENARIO ANALYSIS", [
            ("chart_32_valuation_football_field.png", "Figure 32 (CORE): Valuation Football Field — 52W Range, Trading Comps, DCF Exit, DCF Perpetuity & Scenarios vs. $70.00 Target."),
        ]),
        ("6. UPCOMING CATALYSTS & KEY THESIS RISKS", []),
    ]
    for sec_k, charts in t3_order:
        if sec_k in t3:
            add_sec_heading(doc, sec_k, level=2)
            render_md_lines(doc, t3[sec_k], body_size=8.9)
        for cfile, ccap in charts:
            add_chart(doc, cfile, ccap, width_in=5.75)

    # =========================================================================
    # SECTION 14: COMPREHENSIVE RISK ASSESSMENT & STOP-LOSS TRIGGERS
    # =========================================================================
    add_sec_heading(doc, "14. COMPREHENSIVE RISK ASSESSMENT & THESIS REVERSAL TRIGGERS", level=1)
    if "9. RISK ASSESSMENT" in t1:
        render_md_lines(doc, t1["9. RISK ASSESSMENT"], body_size=9.0)
    if "4. Stop-Loss / Thesis Reversal Triggers" in th:
        add_sec_heading(doc, "Quantitative Thesis Reversal & Upgrade Triggers (Living Thesis Guardrails)", level=2)
        render_md_lines(doc, th["4. Stop-Loss / Thesis Reversal Triggers"], body_size=9.0)

    # =========================================================================
    # APPENDIX A: UPCOMING CATALYST CALENDAR & EXTENDED METRICS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: UPCOMING CATALYST CALENDAR & OPERATING METRICS", level=1)
    if "6. Upcoming Catalyst Calendar" in th:
        render_md_lines(doc, th["6. Upcoming Catalyst Calendar"], body_size=8.7)

    # Extended Unit / Store KPI Table from Excel
    kpi_rows = [
        ["North America Total Coffeehouses"] + [f"{M['rev']['stores_na'][y]:,.0f}" for y in IS_COLS],
        ["International Total Coffeehouses"] + [f"{M['rev']['stores_intl'][y]:,.0f}" for y in IS_COLS],
        ["Global Period-End Coffeehouses"] + [f"{M['rev']['stores_tot'][y]:,.0f}" for y in IS_COLS],
        ["North America Comparable Store Sales (%)"] + [f"{M['rev']['na_sss'][y]*100:+.1f}%" for y in IS_COLS],
        ["Stock-Based Compensation Expense ($M)"] + [f"{M['is']['sbc'][y]:,.1f}" for y in IS_COLS],
        ["Total Consolidated D&A ($M)"] + [f"{M['is']['da'][y]:,.1f}" for y in IS_COLS],
        ["Cash Dividends Declared Per Share ($)"] + [f"${M['is']['dps'][y]:.2f}" for y in IS_COLS],
    ]
    add_styled_table(
        doc,
        ["Extended Operating & Store KPIs"] + IS_HDR[1:],
        kpi_rows,
        col_widths=[2.10] + [0.566] * 9,
        highlight_rows={2, 3},
        font_size=7.0,
        source_note="Source: SBUX FY2024–FY2026 Form 10-K filings & Audited Financial Model (Base Case; FY27E–FY31E [ASSUMPTION]).",
    )

    # =========================================================================
    # APPENDIX B: PRIMARY SEC EDGAR FILINGS & DATA SOURCES
    # =========================================================================
    add_sec_heading(doc, "APPENDIX B: DATA SOURCES, PRIMARY SEC FILINGS & REFERENCES", level=1)
    if "10. DATA SOURCES & PRIMARY CITATIONS" in t1:
        render_md_lines(doc, t1["10. DATA SOURCES & PRIMARY CITATIONS"], body_size=8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_sec_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_paras = [
        "**Draft Status & Internal Analyst Review Requirement:** This report is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared for internal research review and sign-off by [ANALYST NAME — REVIEW REQUIRED] and has NOT been approved for external publication, client distribution, or trade execution.",
        "**No Personalized Investment Advice:** Nothing contained in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell securities of Starbucks Corporation (NASDAQ: SBUX) or any comparable issuer mentioned herein. Investors should conduct independent due diligence and consult registered financial advisors prior to making investment decisions.",
        "**Data Integrity, GAAP/Non-GAAP Separation & Assumptions:** All historical financial figures are sourced directly from Starbucks Corporation's primary SEC filings (FY2024 Form 10-K, FY2025 Form 10-K, FY2026 Form 10-K filed November 12, 2026, Q1–Q3 FY2026 Form 10-Q, 2026 DEF 14A, and 2025–2026 Form 8-K releases; CIK 0000829224) and market close data as of November 27, 2026. GAAP and Non-GAAP metrics are reconciled explicitly; Stock-Based Compensation is strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF UFCF; ASC 842 operating lease liabilities ($9,136.7M) are excluded from financial debt in the EV bridge consistent with GAAP rent expense. All forward projections (FY2027E–FY2031E), scenario weights, WACC parameters, terminal growth rates, and target multiples represent analyst estimates tagged [ASSUMPTION].",
        "**Standardized Rating Definitions:** Buy = 12-month expected price appreciation >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings reflect fundamental valuation relative to current market price and do not account for individual portfolio constraints, tax status, or liquidity preferences.",
        "**Analyst Certification & Sign-Off Block:** Reviewed & Approved By: [ANALYST NAME — REVIEW REQUIRED] | Date: [DATE] | Compliance Status: PENDING HUMAN REVIEW.",
    ]
    for dp in disc_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.10
        add_inline_formatted_runs(p, dp, base_size=8.4, base_color=MUTED_RGB)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Saved institutional DOCX initiation report to {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
