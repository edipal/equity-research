#!/usr/bin/env python3
"""
Task 5 Institutional Initiation Report DOCX Assembler for Shell plc (NYSE: SHEL)
Programmatically generates research/companies/SHEL/reports/SHEL_Initiation_Report_2026-11-30.docx
combining Task 1 prose, Task 2/3 reconciled Excel tables, all 22 Task 4 300 DPI PNG charts,
clickable SEC EDGAR hyperlinks, native Word TOC & page numbers, and Mandatory Disclosures.
"""

from __future__ import annotations
import json
import re
from pathlib import Path
import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/SHEL/data"
REPORTS_DIR = REPO / "research/companies/SHEL/reports"
CHARTS_DIR = REPORTS_DIR / "charts"
DOCX_PATH = REPORTS_DIR / "SHEL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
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


def strip_md_inline(text: str) -> list[tuple[str, bool, bool]]:
    """Parse inline **bold**, *italic*, and `code` cleanly into (segment, bold, italic) tuples with ZERO raw tokens."""
    # Remove backticks first cleanly
    text = text.replace("`", "")
    # Split on **...** first
    tokens = []
    pos = 0
    for m in re.finditer(r"\*\*(.+?)\*\*", text):
        if m.start() > pos:
            tokens.append((text[pos:m.start()], False))
        tokens.append((m.group(1), True))
        pos = m.end()
    if pos < len(text):
        tokens.append((text[pos:], False))

    out = []
    for seg, is_b in tokens:
        p2 = 0
        for m2 in re.finditer(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", seg):
            if m2.start() > p2:
                out.append((seg[p2:m2.start()], is_b, False))
            out.append((m2.group(1), is_b, True))
            p2 = m2.end()
        if p2 < len(seg):
            out.append((seg[p2:], is_b, False))
    # Final safety scrub of any stray markdown markers
    cleaned = []
    for s, b, it in out:
        s = s.replace("**", "").replace("__", "")
        if s:
            cleaned.append((s, b, it))
    return cleaned


def add_rich_paragraph(doc, text: str, font_size=9.5, space_after=4, space_before=0, bold_prefix: str | None = None, indent_in: float = 0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if indent_in > 0:
        p.paragraph_format.left_indent = Inches(indent_in)
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.font.name = "Calibri"
        r0.font.size = Pt(font_size)
        r0.bold = True
        r0.font.color.rgb = NAVY_RGB
    for seg, is_b, is_i in strip_md_inline(text):
        r = p.add_run(seg)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = is_b
        r.italic = is_i
        r.font.color.rgb = DARK_RGB
    return p


def add_heading_styled(doc, text: str, level: int = 1):
    # Clean any leading numbers/markdown and preserve standard finance acronyms
    text = text.replace("**", "").replace("`", "").strip()
    for acr in ("WACC", "USD", "DCF", "LNG", "TAM", "IFRS", "ADR", "CFFO", "EBITDA", "EBIT", "CCS", "EPS", "FCF", "SEC", "EOY", "NYSE", "LSE"):
        text = re.sub(rf"\b{acr}\b", acr, text, flags=re.IGNORECASE)
    h = doc.add_heading(text, level=level)
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    h.paragraph_format.keep_with_next = True
    for run in h.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        if level == 1:
            run.font.size = Pt(14)
        elif level == 2:
            run.font.size = Pt(11.5)
        else:
            run.font.size = Pt(10.5)
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return h


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     right_align_from: int = 1, bold_rows: set[int] | None = None, highlight_rows: set[int] | None = None,
                     font_size: float = 8.0):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = MEDBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart_block(doc, fname: str, caption: str, source: str, width_in: float = 5.85):
    p_img_path = CHARTS_DIR / fname
    if not p_img_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r_c = cap.add_run(caption)
    r_c.font.name = "Calibri"
    r_c.font.size = Pt(9.5)
    r_c.bold = True
    r_c.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.alignment = WD_ALIGN_PARAGRAPH.LEFT
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    r_s = src.add_run(f"Source: {source}")
    r_s.font.name = "Calibri"
    r_s.font.size = Pt(8.0)
    r_s.italic = True
    r_s.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> list[tuple[str, str]]:
    """Split markdown into (heading, body) sections by ## headers."""
    text = md_path.read_text(encoding="utf-8")
    sections = []
    cur_h = None
    buf = []
    for line in text.splitlines():
        if line.startswith("## "):
            if cur_h is not None:
                sections.append((cur_h, "\n".join(buf).strip()))
            cur_h = line[3:].strip()
            buf = []
        else:
            if cur_h is not None:
                buf.append(line)
    if cur_h is not None:
        sections.append((cur_h, "\n".join(buf).strip()))
    return sections


def render_md_body(doc, body: str, base_heading_level: int = 2):
    """Convert markdown prose, ### subheadings, bullet lists, and pipe tables into native Word elements."""
    lines = body.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_styled(doc, ln[4:].strip(), level=min(base_heading_level + 1, 3))
            i += 1
            continue
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Parse pipe table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            b_rows = {idx for idx, r in enumerate(t_rows) if any("**" in c for c in r[:1])}
            hl_rows = {idx for idx, r in enumerate(t_rows) if any(k in r[0].lower() for k in ("total", "median", "blended", "shell plc", "probability-weighted"))}
            fsz = 7.2 if len(hdrs) >= 8 else (7.8 if len(hdrs) >= 6 else 8.2)
            add_styled_table(doc, hdrs, t_rows, right_align_from=1, bold_rows=b_rows, highlight_rows=hl_rows, font_size=fsz)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            bullet_txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_rich_paragraph(doc, bullet_txt, font_size=9.3, space_after=3, bold_prefix="▪  ", indent_in=0.18)
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and len(ln) > 4:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.font.name = "Calibri"; r.font.size = Pt(8.2); r.italic = True; r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Normal paragraph
        add_rich_paragraph(doc, ln, font_size=9.5, space_after=4.5)
        i += 1


def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"


def fmt_usd2(v):
    if v is None: return "—"
    return f"${v:,.2f}"


def build_report():
    exact = json.loads((DATA_DIR / "exact_model_dump.json").read_text())
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())

    doc = docx.Document()
    # Set tight institutional 0.65" margins -> usable width = 7.2" (charts capped <= 5.85")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)

        # Running Header (pages 2+)
        sec.different_first_page_header_footer = True
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Shell plc (NYSE: SHEL) Initiating Coverage  |  2026-11-30")
        rh.font.name = "Calibri"; rh.font.size = Pt(8); rh.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(8); rf1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(8); rf2.font.color.rgb = MUTED_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fftr = sec.first_page_footer.paragraphs[0]
        fftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix B for Important Disclosures  |  Page 1")
        rff.font.name = "Calibri"; rff.font.size = Pt(7.8); rff.font.color.rgb = RED_RGB; rff.bold = True

    # Set default Normal style font to Calibri
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER PAGE
    # =========================================================================
    # Draft Notice Bar
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(4)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.bold = True; rd.font.color.rgb = RED_RGB

    # Dark Navy Masthead Banner Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells
    set_cell_bg(c_l, NAVY_HEX); set_cell_bg(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_r, top=80, bottom=80, left=60, right=100)
    c_l.width = Inches(4.9); c_r.width = Inches(2.3)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  INTEGRATED OIL, GAS & LNG\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(9.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Shell plc (NYSE: SHEL / LSE: SHEL.L)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(17); r2.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r3 = pl.add_run("Global #1 LNG Moat, ARC Montney Scale & 40%–50% CFFO Buyback Flywheel at a 45% Transatlantic Discount")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.italic = True; r3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(15); rr1.bold = True; rr1.font.color.rgb = RGBColor(0xA9, 0xE2, 0x9C)
    rr2 = pr.add_run("12M Target: $115.00 / ADR\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.5); rr2.bold = True; rr2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr3 = pr.add_run("Current Price: $95.47 (2026-11-27)\nUpside: +20.5% | Total Return: +23.7%")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_after = Pt(3)

    # Compact Key Snapshot Grid (2 rows x 4 cols)
    snap_tbl = doc.add_table(rows=2, cols=4)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl, color="D9E1F2")
    snap_cells = [
        ("Report Date / Close", "2026-11-30 / 2026-11-27"),
        ("52-Week Range (ADR)", "$68.62 – $109.37"),
        ("Diluted MCap / EV", "$275.8B / $316.5B"),
        ("LSE / FX / ADR Ratio", "£36.43 | 1.3107 | 2:1"),
        ("Net Debt (Incl / Ex Lease)", "$39.7B / $5.6B (2.7% Gear)"),
        ("Credit Ratings", "Aa2 / A+ (Pos) / AA-"),
        ("FY26E Div / Yield", "$3.12/ADR (3.3%)"),
        ("Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx_c, (k, v) in enumerate(snap_cells):
        cell = snap_tbl.rows[idx_c // 4].cells[idx_c % 4]
        set_cell_bg(cell, GREY_HEX if (idx_c // 4 == 0) else "FFFFFF")
        set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
        p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        rk = p.add_run(k + "\n"); rk.font.name = "Calibri"; rk.font.size = Pt(7.5); rk.font.color.rgb = MUTED_RGB
        rv = p.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.3); rv.bold = True; rv.font.color.rgb = DARK_RGB

    # Page 1 Investment Thesis Highlights (4 crisp ■ bullets)
    p_th = doc.add_paragraph(); p_th.paragraph_format.space_before = Pt(5); p_th.paragraph_format.space_after = Pt(2)
    rth = p_th.add_run("INVESTMENT HIGHLIGHTS")
    rth.font.name = "Calibri"; rth.font.size = Pt(9.5); rth.bold = True; rth.font.color.rgb = NAVY_RGB

    p1_bullets = [
        ("Global #1 LNG Moat Strengthened by ARC Resources & LNG Canada Phase 2: ",
         "Shell leads all international energy majors with ~73–75 mtpa LNG sales (+6% YoY in 9M 2026) and 23.03 mtpa 9M26 liquefaction (+12% YoY via LNG Canada Phase 1). Closing the $16.5B ARC Resources acquisition (Sept 2, 2026; +370 kboe/d Montney) and taking FID on LNG Canada Phase 2 (Sept 2026; doubling Kitimat to 28 mtpa) resolve legacy reserve-life concerns and create a Pacific-facing gas-to-LNG powerhouse."),
        ("40%–50% CFFO Shareholder Distribution Flywheel Driving >10% FCF/Share Compounding: ",
         "Under CEO Wael Sawan's CMD25 framework, Shell returned 52% of CFFO in FY2025 and stepped up quarterly share buybacks from $3.5B to $4.2B (Q2 2026) and $5.0B (announced Oct 29, 2026) alongside a $3.12/ADR annualized dividend (+9.1% YoY). Retiring ~5.5%–6.5% of shares annually compounds diluted ADR EPS from $8.68 (FY27E) to $12.82 (FY31E) even at mid-cycle $75/bbl Brent."),
        ("Cost Discipline & Fortress Balance Sheet Backed by Aa2/A+ Credit Ratings: ",
         "Shell delivered $5.1B of cumulative structural cost reductions by YE2025 (three years ahead of its $5–$7B 2028 target) while pruning low-IRR renewables (signing $2.5B+ Q3 2026 divestments of Sprng Energy, RISEC & EU onshore). Financial net debt ex-IFRS 16 leases stands at just $5.6B (2.7% gearing; 16.6% incl. leases) against $36.4B cash."),
        ("Compelling Valuation — Initiate Buy with $115.00 Target (+20.5% Price Upside / +23.7% Total Return): ",
         "Trading at just 4.29x LTM EV/EBITDA and 11.3% LTM FCF yield (a ~45% transatlantic discount to XOM 8.01x and CVX 6.86x), Shell offers asymmetric upside. Our 50/25/25 blended target ($126.71 DCF Perpetuity @ 8.12% WACC & 1.50% g; $112.26 DCF Exit @ 5.25x; $95.53 Comps) yields $115.00/ADR (Bear $63.12 / Bull $171.68; Prob-Weighted $116.35)."),
    ]
    for b_pref, b_txt in p1_bullets:
        add_rich_paragraph(doc, b_txt, font_size=8.1, space_after=1.8, bold_prefix="■ " + b_pref, indent_in=0.08)

    # Page 1 Figure 1 (compact height so full Financial Summary table fits cleanly on Page 1)
    add_chart_block(doc, "chart_01_stock_price_performance.png",
                    "Figure 1 — Shell plc (NYSE: SHEL) 24-Month Indexed Price Performance vs. XLE & S&P 500",
                    "yfinance market data through 2026-11-27 close ($95.47/ADR).", width_in=4.15)

    # Page 1 Financial Summary Table (FY2023A–FY2028E)
    p_fs = doc.add_paragraph(); p_fs.paragraph_format.space_before = Pt(1); p_fs.paragraph_format.space_after = Pt(2)
    rfs = p_fs.add_run("SUMMARY FINANCIALS & VALUATION SNAPSHOT (IFRS USD MILLIONS, EXCEPT PER-ADR)")
    rfs.font.name = "Calibri"; rfs.font.size = Pt(8.5); rfs.bold = True; rfs.font.color.rgb = NAVY_RGB

    p1_cols = [0, 1, 2, 3, 4, 5, 6]  # FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E
    p1_hdrs = ["Metric ($M, except per-ADR)"] + [exact["periods"][i] for i in p1_cols]
    p1_rows = [
        ["Consolidated Revenue"] + [fmt_m(exact["is"]["6"]["vals"][i]) for i in p1_cols],
        ["IFRS EBITDA"] + [fmt_m(exact["is"]["19"]["vals"][i]) for i in p1_cols],
        ["IFRS EBITDA Margin (%)"] + [fmt_pct(exact["is"]["20"]["vals"][i]) for i in p1_cols],
        ["Net Income (Shell Shareholders)"] + [fmt_m(exact["is"]["29"]["vals"][i]) for i in p1_cols],
        ["Diluted EPS ($/NYSE ADR, 2:1)"] + [fmt_usd2(exact["is"]["39"]["vals"][i]) for i in p1_cols],
        ["Cash Flow from Operations (CFFO)"] + [fmt_m(exact["cf"]["12"]["vals"][i]) for i in p1_cols],
        ["Organic Free Cash Flow"] + [fmt_m(exact["cf"]["37"]["vals"][i]) for i in p1_cols],
        ["Dividends Declared ($/ADR, 2:1)"] + [fmt_usd2(exact["is"]["41"]["vals"][i]) for i in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, right_align_from=1, bold_rows={0, 1, 4, 5}, highlight_rows={4}, font_size=7.0)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4); p_toc.paragraph_format.space_after = Pt(6)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    rtn = p_toc_note.add_run("Note: Table of Contents updates automatically upon opening in Microsoft Word or LibreOffice PDF conversion.")
    rtn.font.name = "Calibri"; rtn.font.size = Pt(8); rtn.italic = True; rtn.font.color.rgb = MUTED_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. Investment Thesis, Key Pillars & Catalyst Roadmap", level=1)
    thesis_secs = parse_md_sections(REPO / "research/companies/SHEL/thesis.md")
    for h, b in thesis_secs:
        if "UPDATE LOG" in h.upper():
            continue
        add_heading_styled(doc, h.title(), level=2)
        render_md_body(doc, b, base_heading_level=2)

    # =========================================================================
    # SECTION 2: COMPANY 101, MANAGEMENT, INDUSTRY & COMPETITIVE ANALYSIS (TASK 1 VERBATIM)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. Company Deep-Dive, Strategy & Industry Landscape", level=1)
    t1_secs = parse_md_sections(REPORTS_DIR / "SHEL_Research_Document_2026-11-30.md")

    # Map inline Task 4 charts directly into matching Company 101 sections!
    T1_CHART_HOOKS = {
        "4. PRODUCTS": [
            ("chart_06_segment_profitability_9m26.png",
             "Figure 6 — Segment Profitability Inflection: 9M 2026 Adjusted Earnings & EBITDA",
             "Shell plc Q3 2026 Form 6-K Note 2 & APM A (filed 2026-10-29)."),
            ("chart_07_lng_volume_growth.png",
             "Figure 7 — Global #1 LNG Franchise: Liquefaction & Total Sales Volume Growth (FY2023A–FY2031E)",
             "Shell FY2025 Form 20-F, Q3 2026 6-K, CMD25 Guidance & Analyst Projections [ASSUMPTION]."),
            ("chart_08_production_arc_ramp.png",
             "Figure 8 — Total Oil & Gas Production Profile: ARC Resources & Deepwater Ramp (kboe/d)",
             "Shell FY2025 20-F, Q3 2026 6-K Note 8 (ARC Resources) & Analyst Projections [ASSUMPTION]."),
        ],
        "6. GLOBAL ENERGY": [
            ("chart_05_commodity_price_deck.png",
             "Figure 5 — Commodity Price Deck: Historical Actuals & Bear / Base / Bull Forecasts",
             "Shell FY2025 Form 20-F (p.42), yfinance spot (2026-11-27) & Analyst Scenario Deck [ASSUMPTION]."),
        ],
        "8. MARKET OPPORTUNITY": [
            ("chart_09_global_lng_tam.png",
             "Figure 9 — Secular Global LNG Market Expansion (TAM) & Shell Market Share (2024A–2040E)",
             "Shell LNG Outlook, IEA Scenarios, FY2025 20-F & Analyst Estimates [ASSUMPTION]."),
        ],
    }

    for h, b in t1_secs:
        if "TABLE OF CONTENTS" in h.upper() or "DATA SOURCES" in h.upper():
            continue
        add_heading_styled(doc, h.title() if h.isupper() else h, level=2)
        render_md_body(doc, b, base_heading_level=2)
        for key_prefix, ch_list in T1_CHART_HOOKS.items():
            if h.upper().startswith(key_prefix):
                for cf, ccap, csrc in ch_list:
                    add_chart_block(doc, cf, ccap, csrc, width_in=5.8)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS, CAPITAL ALLOCATION & SCENARIOS (TASK 2)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Financial Analysis, 3-Statement Projections & Scenario Modeling", level=1)

    add_heading_styled(doc, "3.1 Historical Financial Performance & FY2026E–FY2031E Projection Assumptions", level=2)
    add_rich_paragraph(
        doc,
        "Shell's consolidated financial trajectory reflects the interplay between cyclical hydrocarbon benchmarks and structural self-help under CEO Wael Sawan. In FY2025, average Brent crude moderated to $69.1/bbl (from $80.8/bbl in FY2024 and $82.6/bbl in FY2023), driving consolidated IFRS revenue down 6.1% YoY to $266,886M, IFRS EBITDA to $54,499M (20.4% margin), and CFFO to $42,863M (FY2025 Form 20-F, p. 213–217). Crucially, however, Shell's achievement of $5.1B in cumulative structural cost reductions by year-end 2025 (three years ahead of CMD25 targets) and lower impairments lifted GAAP/IFRS net income attributable to shareholders +10.8% YoY to $17,837M ($6.00 diluted EPS per NYSE ADR). In 9M 2026, geopolitical crude strength (Brent spot $95.44/bbl on November 27, 2026), strong refining cracks, LNG Canada Phase 1 ramp-up, and initial ARC Resources volumes propelled LTM Q3 2026A revenue to $321,296M, IFRS EBITDA to $73,832M (23.0% margin), IFRS net income to $32,708M ($11.47/ADR), and CFFO to $57,976M (Q3 2026 Form 6-K)."
    )
    add_rich_paragraph(
        doc,
        "For our Base Case projections [ASSUMPTION], we bridge FY2026E using 9M 2026 actuals plus Q4 2026 spot conditions ($92/bbl full-year Brent average, $352,036M revenue, $84,394M IFRS EBITDA, $65,121M CFFO) and then enforce disciplined mid-cycle commodity mean reversion across FY2027E–FY2031E: Brent normalizes to $80/bbl in FY2027E, $76/bbl in FY2028E, and $75/bbl in FY2029E–FY2031E; EU TTF/LNG normalizes to $10.2–$10.8/MMBtu through the 2027–2028 global liquefaction wave; and indicative refining cracks revert from $12.5/bbl (FY26E) to $7.8–$8.0/bbl. Operational volume expansion—driven by full-year ARC Resources output (~370 kboe/d Montney) and 4.5% annual LNG sales growth (75.5 to 94.1 mtpa)—combined with remaining CMD25 cost discipline lifts mid-cycle IFRS EBITDA from $66,792M in FY2027E (21.1% margin) to $72,342M by FY2031E (22.0% margin), with Stock-Based Compensation ($800M–$875M/yr) strictly expensed inside EBIT."
    )

    # Chart 02, 03, 04
    add_chart_block(doc, "chart_02_revenue_and_growth.png",
                    "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K & Analyst Base Case Model [ASSUMPTION].")
    add_chart_block(doc, "chart_03_revenue_by_product_stacked_area.png",
                    "Figure 3 — Third-Party Revenue by IFRS Operating Segment (FY2023A–FY2031E)",
                    "Shell FY2025 Form 20-F Note 7, Q3 2026 Form 6-K Note 2 & Analyst Base Case Model [ASSUMPTION].")
    add_chart_block(doc, "chart_04_revenue_by_geography_stacked_bar.png",
                    "Figure 4 — Consolidated Revenue by Geographic Origin (FY2023A–FY2031E)",
                    "Shell FY2025 Form 20-F Note 7 (p. 249) & Analyst Geographic Mix Projections [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY2023A–FY2031E, 9 annual columns)
    add_heading_styled(doc, "3.2 Consolidated Income Statement & CCS Earnings Reconciliation (FY2023A–FY2031E)", level=2)
    ann_i = [0, 1, 2, 4, 5, 6, 7, 8, 9]
    is_hdrs = ["IFRS Income Statement ($M)"] + [exact["periods"][i] for i in ann_i]
    is_table_rows = [
        ["Consolidated Revenue"] + [fmt_m(exact["is"]["6"]["vals"][i]) for i in ann_i],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(exact["is"]["7"]["vals"][i]) for i in ann_i],
        ["Purchases (Crude/Feedstock)"] + [fmt_m(exact["is"]["9"]["vals"][i]) for i in ann_i],
        ["Gross Profit"] + [fmt_m(exact["is"]["10"]["vals"][i]) for i in ann_i],
        ["  Gross Margin (%)"] + [fmt_pct(exact["is"]["11"]["vals"][i]) for i in ann_i],
        ["Share of JV & Assoc. Profit"] + [fmt_m(exact["is"]["8"]["vals"][i]) for i in ann_i],
        ["Production & Mfg Expenses"] + [fmt_m(exact["is"]["12"]["vals"][i]) for i in ann_i],
        ["SG&A Expenses"] + [fmt_m(exact["is"]["13"]["vals"][i]) for i in ann_i],
        ["R&D + Exploration"] + [fmt_m(exact["is"]["14"]["vals"][i] + exact["is"]["15"]["vals"][i]) for i in ann_i],
        ["DD&A (incl. ROU & Imp.)"] + [fmt_m(exact["is"]["16"]["vals"][i]) for i in ann_i],
        ["Operating Income (IFRS EBIT)"] + [fmt_m(exact["is"]["17"]["vals"][i]) for i in ann_i],
        ["  EBIT Margin (%)"] + [fmt_pct(exact["is"]["18"]["vals"][i]) for i in ann_i],
        ["IFRS EBITDA (EBIT + DD&A)"] + [fmt_m(exact["is"]["19"]["vals"][i]) for i in ann_i],
        ["  IFRS EBITDA Margin (%)"] + [fmt_pct(exact["is"]["20"]["vals"][i]) for i in ann_i],
        ["Net Interest & Other Non-Op"] + [fmt_m(exact["is"]["21"]["vals"][i] + exact["is"]["22"]["vals"][i] - exact["is"]["23"]["vals"][i]) for i in ann_i],
        ["Income Before Tax (EBT)"] + [fmt_m(exact["is"]["24"]["vals"][i]) for i in ann_i],
        ["Taxation Charge"] + [fmt_m(exact["is"]["25"]["vals"][i]) for i in ann_i],
        ["Net Income (Shell Shhldrs)"] + [fmt_m(exact["is"]["29"]["vals"][i]) for i in ann_i],
        ["Diluted EPS ($/Ord — XBRL)"] + [fmt_usd2(exact["is"]["37"]["vals"][i]) for i in ann_i],
        ["Diluted EPS ($/ADR, 2:1)"] + [fmt_usd2(exact["is"]["39"]["vals"][i]) for i in ann_i],
        ["Adjusted Earnings (CCS)"] + [fmt_m(exact["is"]["47"]["vals"][i]) for i in ann_i],
        ["Memo: SBC Expensed"] + [fmt_m(exact["is"]["49"]["vals"][i]) for i in ann_i],
    ]
    add_styled_table(doc, is_hdrs, is_table_rows, right_align_from=1, bold_rows={0, 3, 10, 12, 15, 17, 19, 20}, highlight_rows={12, 17, 19}, font_size=6.8)

    add_chart_block(doc, "chart_10_gross_margin_and_opex.png",
                    "Figure 10 — Gross Margin & Structural Cost Reduction Trajectory (% of Revenue)",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K & Analyst Base Case Model [ASSUMPTION].")
    add_chart_block(doc, "chart_11_ebitda_ebit_margins.png",
                    "Figure 11 — IFRS EBITDA, EBIT & Margin Normalization (FY2023A–FY2031E)",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K & Analyst Base Case Model [ASSUMPTION].")
    add_chart_block(doc, "chart_17_ifrs_vs_ccs_reconciliation.png",
                    "Figure 17 — Accounting Quality: IFRS Net Income vs. CCS Adjusted Earnings (FY2023A–LTM Q3 26A)",
                    "Shell FY2025 Form 20-F Note 7 & Q3 2026 Form 6-K Note 2.")

    # Section 3.3: Cash Flow, CapEx & Buyback Flywheel
    add_heading_styled(doc, "3.3 Cash Flow Generation, CapEx Discipline & 40%–50% CFFO Buyback Flywheel", level=2)
    add_rich_paragraph(
        doc,
        "Shell's cash conversion and capital return discipline sit at the core of our Buy thesis. Under CMD25 guidelines, management maintains an organic Cash CapEx envelope of $20B–$22B/yr (after absorbing the $3.3B cash component of ARC Resources in Q3 2026) while distributing 40%–50% of CFFO through the cycle via a 4% annual progressive dividend ($3.12/ADR in FY2026E rising to $3.80/ADR by FY2031E) and aggressive share cancellations. In our Base Case (45% CFFO payout), Shell executes $14.4B of buybacks in FY2026E and $14.3B–$17.4B annually across FY2027E–FY2031E—retiring roughly 26% of ending ADR-equivalent shares over the next five years (from 2,865M at Q3 2026 to 2,127M by FY2031E) and driving >10% organic FCF/ADR compounding from FY2027E through FY2031E."
    )

    cf_hdrs = ["IFRS Cash Flow Statement ($M)"] + [exact["periods"][i] for i in ann_i]
    cf_rows = [
        ["Cash Flow from Operations (CFFO)"] + [fmt_m(exact["cf"]["12"]["vals"][i]) for i in ann_i],
        ["Capital Expenditure (PP&E)"] + [fmt_m(exact["cf"]["15"]["vals"][i]) for i in ann_i],
        ["JV & Equity Investments"] + [fmt_m(exact["cf"]["16"]["vals"][i]) for i in ann_i],
        ["Total Cash CapEx (Shell Def.)"] + [fmt_m(exact["cf"]["17"]["vals"][i]) for i in ann_i],
        ["Divestment Proceeds"] + [fmt_m(exact["cf"]["18"]["vals"][i]) for i in ann_i],
        ["Cash Flow from Investing (CFI)"] + [fmt_m(exact["cf"]["20"]["vals"][i]) for i in ann_i],
        ["Net Debt Issuance / (Repayment)"] + [fmt_m(exact["cf"]["23"]["vals"][i]) for i in ann_i],
        ["Interest Paid (IFRS CFF)"] + [fmt_m(exact["cf"]["24"]["vals"][i]) for i in ann_i],
        ["Cash Dividends Paid (Shell)"] + [fmt_m(exact["cf"]["25"]["vals"][i]) for i in ann_i],
        ["Share Repurchases (Buybacks)"] + [fmt_m(exact["cf"]["27"]["vals"][i]) for i in ann_i],
        ["Cash Flow from Financing (CFF)"] + [fmt_m(exact["cf"]["29"]["vals"][i]) for i in ann_i],
        ["Ending Cash & Equivalents"] + [fmt_m(exact["cf"]["33"]["vals"][i]) for i in ann_i],
        ["Organic FCF (CFFO-CapEx-Int)"] + [fmt_m(exact["cf"]["37"]["vals"][i]) for i in ann_i],
        ["Organic FCF per ADR ($/ADR)"] + [fmt_usd2(exact["cf"]["38"]["vals"][i]) for i in ann_i],
        ["Shareholder Returns (% CFFO)"] + [fmt_pct(exact["cf"]["40"]["vals"][i]) for i in ann_i],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, right_align_from=1, bold_rows={0, 3, 5, 9, 10, 11, 12, 13, 14}, highlight_rows={0, 12, 14}, font_size=6.8)

    add_chart_block(doc, "chart_12_cffo_capex_fcf.png",
                    "Figure 12 — Cash Flow Machine: CFFO, Disciplined CapEx & Organic Free Cash Flow ($B)",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K, CMD25 Guidance & Analyst Base Model [ASSUMPTION].")
    add_chart_block(doc, "chart_13_shareholder_returns_flywheel.png",
                    "Figure 13 — Capital Allocation Flywheel: Dividends, Buybacks & Per-ADR Share Shrinking",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K ($5.0B Q3 Buyback) & Analyst Base Model [ASSUMPTION].")
    add_chart_block(doc, "chart_15_per_adr_eps_fcf_dps.png",
                    "Figure 15 — Per-ADR Compounding: Diluted EPS, Organic FCF/ADR & Progressive Dividend",
                    "Shell FY2025 Form 20-F, Q3 2026 Form 6-K & Analyst Base Model (2:1 ADR Ratio) [ASSUMPTION].")
    add_chart_block(doc, "chart_25_capex_by_segment.png",
                    "Figure 18 — Capital Allocation Discipline: Cash CapEx by Segment (FY2023A–9M 2026A)",
                    "Shell FY2025 Form 20-F Note 7 & Q3 2026 Form 6-K Note 2.")

    # Section 3.4: Balance Sheet, IFRS 16 Leases & Credit Fortress
    add_heading_styled(doc, "3.4 Balance Sheet, Net Debt (Incl. vs. Ex-IFRS 16 Leases) & Liquidity", level=2)
    add_rich_paragraph(
        doc,
        "Shell's balance sheet is among the strongest in global energy. At September 30, 2026, Total Debt including $34,147M of IFRS 16 lease liabilities stood at $76,075M against $36,425M of cash and equivalents, yielding reported Net Debt of $39,733M (16.6% gearing, including $83M net debt-related derivatives/collateral) and Financial Net Debt excluding lease liabilities of just $5,586M (2.7% gearing ex-leases; Q3 2026 Form 6-K APM E). Cash alone covers every scheduled bond and bank maturity through 2030 ($20.2B due 2026–2030), supplemented by an undrawn $8.0B revolving credit facility extended to 2030–2032 and $20.0B in undrawn commercial paper capacity (FY2025 Form 20-F Note 21). Across all historical periods and all forecast years in Bear, Base, and Bull scenarios, our integrated 3-statement model balances with an exact $0.00 Balance Sheet Check."
    )

    bs_cols = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9]
    bs_hdrs_lbl = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_m(exact["bs"]["16"]["vals"][i]) for i in bs_cols],
        ["Total Current Assets"] + [fmt_m(exact["bs"]["17"]["vals"][i]) for i in bs_cols],
        ["Net PP&E (incl. ROU)"] + [fmt_m(exact["bs"]["9"]["vals"][i]) for i in bs_cols],
        ["JVs, Assoc. & Securities"] + [fmt_m(exact["bs"]["8"]["vals"][i]) for i in bs_cols],
        ["TOTAL ASSETS"] + [fmt_m(exact["bs"]["18"]["vals"][i]) for i in bs_cols],
        ["Total Gross Debt (incl. Leases)"] + [fmt_m(exact["bs"]["28"]["vals"][i]) for i in bs_cols],
        ["  Of which: IFRS 16 Leases"] + [fmt_m(exact["bs"]["42"]["vals"][i]) for i in bs_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(exact["bs"]["29"]["vals"][i]) for i in bs_cols],
        ["TOTAL EQUITY (incl. NCI)"] + [fmt_m(exact["bs"]["36"]["vals"][i]) for i in bs_cols],
        ["Balance Check (= 0.00)"] + [fmt_m(exact["bs"]["38"]["vals"][i]) for i in bs_cols],
        ["Net Debt (Incl. Leases)"] + [fmt_m(exact["bs"]["45"]["vals"][i]) for i in bs_cols],
        ["Net Debt (Excl. Leases)"] + [fmt_m(exact["bs"]["46"]["vals"][i]) for i in bs_cols],
        ["Gearing % (Incl. Leases)"] + [fmt_pct(exact["bs"]["47"]["vals"][i]) for i in bs_cols],
        ["Gearing % (Excl. Leases)"] + [fmt_pct(exact["bs"]["48"]["vals"][i]) for i in bs_cols],
    ]
    add_styled_table(doc, ["IFRS Balance Sheet ($M)"] + bs_hdrs_lbl, bs_rows, right_align_from=1, bold_rows={4, 5, 7, 8, 9, 10, 11}, highlight_rows={4, 9, 10}, font_size=6.5)

    add_chart_block(doc, "chart_16_net_debt_gearing_leases.png",
                    "Figure 16 — Balance Sheet Fortress: Net Debt (Incl. vs. Ex-IFRS 16 Leases) & Gearing",
                    "Shell FY2025 Form 20-F Note 21, Q3 2026 Form 6-K APM E & Analyst Base Model [ASSUMPTION].")
    add_chart_block(doc, "chart_26_debt_maturity_schedule.png",
                    "Figure 18B — Contractual Debt Maturity Profile (Ex-Leases) vs. Cash Liquidity ($36.4B)",
                    "Shell FY2025 Form 20-F Note 21 (p. 262) & Q3 2026 Form 6-K Cash Balance.")

    # Section 3.5: Bear / Base / Bull Scenario Analysis
    add_heading_styled(doc, "3.5 Bear / Base / Bull Scenario Operating Summary", level=2)
    add_chart_block(doc, "chart_14_scenario_ebitda_eps.png",
                    "Figure 14 — Bear / Base / Bull Scenario Operating & Per-ADR Earnings Comparison",
                    "Analyst 3-Statement Model Scenarios Tab (Case 1 / 2 / 3 live recalculation) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 COMPLETE + CHARTS 28–33)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Multi-Methodology Valuation Analysis & 12-Month Target Price", level=1)
    t3_secs = parse_md_sections(REPORTS_DIR / "SHEL_Valuation_Analysis_2026-11-30.md")

    T3_CHART_HOOKS = {
        "2. MULTI-METHODOLOGY": [
            ("chart_32_valuation_football_field.png",
             "Figure 23 — Shell plc (NYSE: SHEL) Valuation Football Field ($/ADR)",
             "Analyst Valuation Summary Tab (50% DCF Perp / 25% DCF Exit / 25% Comps); Close 2026-11-27."),
        ],
        "4. DISCOUNTED CASH FLOW": [
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 19 — Perpetuity DCF 5×5 Sensitivity Heatmap ($/ADR; Base = $126.71, Current = $95.47)",
             "Live SUMPRODUCT 5×5 Sensitivity Table (DCF!B74:G79); Center cell $126.71 matches DCF!C58.", 5.25),
            ("chart_29_dcf_value_bridge_waterfall.png",
             "Figure 20 — Perpetuity DCF Enterprise-to-Equity Value Bridge ($366.0B = $126.71/ADR)",
             "Analyst DCF Tab (WACC 8.12%, g 1.50%, 2,888.4M Diluted ADRs) [ASSUMPTION].", 5.85),
        ],
        "5. COMPARABLE COMPANY": [
            ("chart_30_comps_scatter_fcf_multiple.png",
             "Figure 21 — Transatlantic Valuation Discount: LTM EV/EBITDA vs. FCF Yield (10 Peers + SHEL)",
             "yfinance market close 2026-11-27 (FX-adjusted USD) & Shell Q3 2026 Form 6-K.", 5.75),
            ("chart_31_peer_multiples_bar.png",
             "Figure 22 — Integrated Oil & Gas Peer Multiples Benchmarking (EV/EBITDA & EV/DACF)",
             "yfinance market close 2026-11-27 (FX-adjusted USD) & Shell Q3 2026 Form 6-K.", 5.85),
        ],
        "6. BEAR / BASE / BULL": [
            ("chart_33_bear_base_bull_prices.png",
             "Figure 24 — Risk/Reward Skew: Bear / Base / Bull Scenarios & Probability-Weighted Value",
             "Analyst Valuation Summary Tab (25% Bear / 50% Base / 25% Bull) [ASSUMPTION].", 5.75),
        ],
    }

    for h, b in t3_secs:
        add_heading_styled(doc, h.title() if h.isupper() else h, level=2)
        render_md_body(doc, b, base_heading_level=2)
        for key_prefix, ch_list in T3_CHART_HOOKS.items():
            if h.upper().startswith(key_prefix):
                for item in ch_list:
                    cf, ccap, csrc = item[0], item[1], item[2]
                    w_in = item[3] if len(item) > 3 else 5.8
                    add_chart_block(doc, cf, ccap, csrc, width_in=w_in)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & PRIMARY FILINGS (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: Data Sources, Primary SEC Filings & References", level=1)
    sources = [
        ("Shell plc FY2025 Annual Report on Form 20-F (CIK 0001306965, filed 2026-03-12)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000162828026017024/shel-20251231.htm"),
        ("Shell plc Q3 2026 & 9M 2026 Unaudited Condensed Interim Financial Report (Form 6-K Ex-99.2, filed 2026-10-29)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000162828026068044/quarterlyexhibit992-q32026.htm"),
        ("Shell plc $5.0 Billion Q3 2026 Share Buyback Programme Announcement (Form 6-K Ex-99.2, filed 2026-10-29)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000117184326006962/exh_992.htm"),
        ("Shell plc 2027 Quarterly Interim Dividend Timetable (Form 6-K Ex-99.3, filed 2026-10-29)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000117184326006962/exh_993.htm"),
        ("Shell plc Capital Markets Day 2025 Strategic & Financial Targets (Form 6-K, filed 2025-03-25)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000117184325001679/f6k_032525.htm"),
        ("Shell plc H1 2026 Unaudited Condensed Interim Financial Report (Form 6-K, filed 2026-07-30)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000162828026050763/shel-20260630.htm"),
        ("Shell plc Q1 2026 Unaudited Condensed Interim Financial Report (Form 6-K, filed 2026-05-07)",
         "https://www.sec.gov/Archives/edgar/data/1306965/000162828026031628/quarterlyexhibit992-q12026.htm"),
        ("Shell Investor Relations — ARC Resources Ltd. Acquisition Completion Release (2026-09-02)",
         "https://www.shell.com/news-and-insights/newsroom/news-and-media-releases/2026/shell-completes-acquisition-of-arc-resources.html"),
        ("Shell Investor Relations — Credit Ratings (Moody's Aa2, S&P A+ Positive, Fitch AA-, accessed 2026-11-30)",
         "https://www.shell.com/investors/debt-information/credit-ratings.html"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001306965, ifrs-full taxonomy, verified 2026-11-30)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001306965.json"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.left_indent = Inches(0.15)
        r0 = p.add_run("▪  ")
        r0.font.name = "Calibri"; r0.font.size = Pt(9); r0.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    add_rich_paragraph(
        doc,
        "Market prices, historical OHLCV series, US 10Y Treasury yield (^TNX = 4.936%), spot FX rates (GBP/USD 1.3107, EUR/USD 1.0972, CAD/USD 0.7020, NOK/USD 0.1025), commodity futures (Brent BZ=F $95.44/bbl, WTI CL=F $83.08/bbl, Henry Hub NG=F $3.49/MMBtu), and 10-peer comparable company market figures sourced via yfinance as of the 2026-11-27 market close.",
        font_size=8.8, space_before=4, space_after=6
    )

    # =========================================================================
    # APPENDIX B: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_styled(doc, "Appendix B: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        ("Draft Status & Internal Review Restriction: ",
         "THIS DOCUMENT IS A DRAFT PREPARED SOLELY FOR INTERNAL ANALYST REVIEW AND DISCUSSION. It has not undergone final supervisory research approval and must not be published, redistributed externally, or relied upon as a final institutional research publication."),
        ("Not Investment Advice / No Solicitation: ",
         "Nothing in this draft report constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy, sell, or hold any security, American Depositary Receipt (ADR), ordinary share, or derivative instrument of Shell plc or any comparable company mentioned herein. Investors should make independent decisions in consultation with qualified financial, tax, and legal advisors."),
        ("Methodology, [ASSUMPTION] & Accounting Disclosures: ",
         "Historical audited figures (FY2023A–FY2025A) and unaudited interim figures (Q1–Q3 2026A) are extracted directly from Shell plc's IFRS SEC Form 20-F and Form 6-K filings in USD. All forward-looking projections (FY2026E–FY2031E), commodity price decks, WACC inputs, terminal growth rates, and peer valuation ranges represent analyst estimates tagged [ASSUMPTION] and are inherently subject to material market, geopolitical, operational, and regulatory uncertainty. IFRS GAAP metrics and Non-GAAP Alternative Performance Measures (CCS Adjusted Earnings, Adjusted EBITDA, Net Debt incl. vs. ex-IFRS 16 leases) are explicitly separated and reconciled throughout. All per-ADR figures strictly reflect Shell's contractual 2:1 ordinary-share-to-NYSE-ADR ratio. Stock-Based Compensation is strictly expensed in IFRS EBIT and DCF UFCF."),
        ("Rating Scale Definition: ",
         "Ratings are assigned on a standardized 12-month expected price return scale relative to current market price: Buy (>= +15.0%), Hold (-10.0% to +15.0%), and Sell (<= -10.0%)."),
        ("Review Sign-Off Block: ",
         "Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30."),
    ]
    for pref, body_t in disclosures:
        add_rich_paragraph(doc, body_t, font_size=8.5, space_after=4, bold_prefix=pref)

    DOCX_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(DOCX_PATH)
    print(f"Successfully assembled DOCX: {DOCX_PATH} ({DOCX_PATH.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
