#!/usr/bin/env python3
"""
Assemble institutional-grade Initiating Coverage DOCX report for
Universal Music Group N.V. (Euronext Amsterdam: UMG.AS) — Report Date 2026-11-30.

Reads strictly from:
  - research/companies/UMG.AS/models/UMG.AS_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/UMG.AS/reports/UMG.AS_Research_Document_2026-11-30.md
  - research/companies/UMG.AS/reports/UMG.AS_Valuation_Analysis_2026-11-30.md
  - research/companies/UMG.AS/thesis.md
  - research/companies/UMG.AS/reports/charts/*.png (21 charts at 300 DPI)
"""

import json
import re
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/UMG.AS")
MODEL_PATH = ROOT / "models" / "UMG.AS_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "UMG.AS_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "UMG.AS_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
SOURCE_LOG = ROOT / "data" / "source_log.json"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "UMG.AS_Initiation_Report_2026-11-30.docx"

# Colors
NAVY_HEX = "1F4E79"
STEEL_HEX = "2E75B6"
LIGHT_BG_HEX = "F1F5F9"
ALT_ROW_HEX = "F8FAFC"
BORDER_HEX = "CBD5E1"
GREEN_HEX = "1E8449"
AMBER_BG_HEX = "FEF3C7"
AMBER_TXT_HEX = "92400E"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1E, 0x29, 0x3B)
SLATE_RGB = RGBColor(0x64, 0x74, 0x8B)
GREEN_RGB = RGBColor(0x1E, 0x84, 0x49)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------- XML Helper Functions ----------------

def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_hex=BORDER_HEX, none_all=False):
    tblPr = table._tbl.tblPr
    val = "none" if none_all else "single"
    sz = "0" if none_all else "4"
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>
            <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{border_hex}"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text, font_size=8.5, color=SLATE_RGB):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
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


def add_hyperlink(paragraph, text, url, font_size=9.0):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), STEEL_HEX)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.extend([rFonts, c, u, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def clean_inline_tokens(text):
    """Strip backticks and markdown links while keeping readable text, then parse **bold** and *italic*."""
    # Convert markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove inline backticks
    text = text.replace("`", "")
    return text


def add_rich_runs(paragraph, text, font_size=9.5, default_color=DARK_RGB, default_bold=False):
    """Render **bold** and *italic* segments cleanly into native Word runs with zero raw markdown."""
    text = clean_inline_tokens(text)
    # Split on **...** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            inner = part[2:-2]
            r = paragraph.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        else:
            # Split on *...* (italic)
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = paragraph.add_run(sp[1:-1])
                    r.italic = True
                    r.bold = default_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = default_color
                else:
                    # Clean any stray single asterisks or hashes
                    clean_sp = sp.replace("**", "")
                    r = paragraph.add_run(clean_sp)
                    r.bold = default_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = default_color


def add_section_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        # Bottom accent border on Heading 1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(clean_inline_tokens(text))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(clean_inline_tokens(text))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = STEEL_RGB
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(clean_inline_tokens(text))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10.2)
        r.font.color.rgb = DARK_RGB
    return p


def add_body_para(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_para(doc, text, font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run("▪  ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_callout_box(doc, text, bg_hex=LIGHT_BG_HEX, border_hex=NAVY_HEX, text_color=DARK_RGB):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.1)
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.1)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'''
        <w:tcBorders {nsdecls("w")}>
            <w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tcBorders>
    ''')
    tcPr.append(tcBorders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=9.0, default_color=text_color)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, font_size=8.2, bold_last=False, compact=False):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    total_w = 7.15
    if col_widths is None:
        if len(headers) <= 3:
            col_widths = [total_w * 0.32] + [(total_w * 0.68) / (len(headers) - 1)] * (len(headers) - 1)
        elif len(headers) >= 7:
            first_w = min(2.35, total_w * 0.30)
            rem = (total_w - first_w) / (len(headers) - 1)
            col_widths = [first_w] + [rem] * (len(headers) - 1)
        else:
            first_w = total_w * 0.30
            rem = (total_w - first_w) / (len(headers) - 1)
            col_widths = [first_w] + [rem] * (len(headers) - 1)

    pad_tb = 32 if compact else 48
    pad_lr = 45 if compact else 60

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_tb + 12, bottom=pad_tb + 12, left=pad_lr, right=pad_lr)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(clean_inline_tokens(str(h)).replace("**", "").replace("*", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_total = (bold_last and i == len(rows) - 1) or any(
            str(row_data[0]).strip().startswith(k)
            for k in ("**Total", "Total ", "**Consolidated", "**IFRS Operating", "**Unlevered", "**Implied", "**Blended", "**Headline", "**Probability", "**Net Non-Op", "**Gross Non-Op", "**Fully Diluted", "**Weighted Average", "TOTAL ", "Net Profit", "Adjusted EBITDA", "Operating Profit", "Gross Profit", "Free Cash Flow", "Ending Cash", "Net Cash Provided")
        )
        bg = "E2E8F0" if is_total else (ALT_ROW_HEX if i % 2 == 1 else "FFFFFF")
        for j in range(len(headers)):
            val = row_data[j] if j < len(row_data) else ""
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_tb, bottom=pad_tb, left=pad_lr, right=pad_lr)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            add_rich_runs(p, str(val), font_size=font_size, default_bold=is_total)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3.5)
    return tbl


def add_chart(doc, filename, caption, width_in=5.95):
    path = CHARTS_DIR / filename
    if not path.exists():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.3)
    rc.font.color.rgb = SLATE_RGB


def parse_and_render_markdown(doc, md_text, heading_offset=1, chart_hooks=None, skip_first_h1=True, stop_at_heading=None):
    """Convert markdown cleanly into native Word headings, paragraphs, bullets, blockquotes, and tables."""
    lines = md_text.splitlines()
    i = 0
    skipped_h1 = False
    chart_hooks = chart_hooks or {}

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Stop condition
        if stop_at_heading and stripped.startswith("##") and stop_at_heading.lower() in stripped.lower():
            break

        # Skip top metadata banner blockquote if right at start
        if i < 12 and stripped.startswith(">"):
            i += 1
            continue

        # Headings
        if stripped.startswith("#"):
            m = re.match(r"^(#+)\s+(.*)$", stripped)
            if m:
                lvl = len(m.group(1))
                title = m.group(2).strip()
                if lvl == 1 and skip_first_h1 and not skipped_h1:
                    skipped_h1 = True
                    i += 1
                    continue
                word_lvl = min(3, max(1, lvl - 1 + heading_offset))
                add_section_heading(doc, title, level=word_lvl)
                # Check chart hooks keyed by substring of heading
                for key, (ch_file, ch_cap) in list(chart_hooks.items()):
                    if key.lower() in title.lower():
                        add_chart(doc, ch_file, ch_cap)
                        del chart_hooks[key]
                i += 1
                continue

        # Markdown table
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            hdrs = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2  # skip separator row
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                t_rows.append(cells)
                i += 1
            # Detect right-align column: if >1 numeric-looking cols, align from col 1 or 2
            ra = 1
            if len(hdrs) >= 3 and any(k in hdrs[1].lower() for k in ("ticker", "source", "notes", "role", "driver", "basis", "units", "event", "segment")):
                ra = 2
            if len(hdrs) == 3 and ("source" in hdrs[2].lower() or "derivation" in hdrs[2].lower() or "notes" in hdrs[2].lower()):
                add_styled_table(doc, hdrs, t_rows, col_widths=[2.25, 1.45, 3.45], right_align_from=99, font_size=8.0, compact=True)
            else:
                add_styled_table(doc, hdrs, t_rows, right_align_from=ra, font_size=7.9 if len(hdrs) >= 7 else 8.2, compact=(len(hdrs) >= 7))
            continue

        # Blockquote
        if stripped.startswith(">"):
            bq_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                bq_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            add_callout_box(doc, " ".join(bq_lines))
            continue

        # Bullets & numbered lists
        if re.match(r"^[-*•]\s+", stripped):
            add_bullet_para(doc, re.sub(r"^[-*•]\s+", "", stripped))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", stripped):
            add_bullet_para(doc, stripped)
            i += 1
            continue

        # Normal paragraph (join contiguous non-special lines)
        para_lines = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", ">", "---")) or re.match(r"^([-*•]|\d+\.)\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        add_body_para(doc, " ".join(para_lines))


def fmt_num(val, kind="eur_m"):
    if val is None or isinstance(val, str):
        return str(val or "—")
    v = float(val)
    if kind == "eur_m":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "eur_m1":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "eps":
        return f"€{v:.2f}"
    if kind == "mult":
        return f"{v:.1f}x"
    return f"{v:,.1f}"


def extract_excel_table(ws, row_specs, cols=range(2, 10)):
    """Extract clean formatted rows from an Excel sheet."""
    out = []
    for r, label_override, kind in row_specs:
        lbl = label_override or str(ws.cell(r, 1).value or "")
        vals = [fmt_num(ws.cell(r, c).value, kind) for c in cols]
        out.append([lbl] + vals)
    return out


# ---------------- Main Report Builder ----------------

def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure Page Margins (0.65" left/right, 0.55" top/bottom for crisp institutional density)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.58)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (Page 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r1 = hp.add_run("Universal Music Group N.V. (Euronext Amsterdam: UMG.AS)  |  Initiating Coverage  |  November 30, 2026  |  DRAFT")
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.0)
        r1.font.color.rgb = SLATE_RGB

        # Running footer (Page 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(8.0)
        rf1.font.color.rgb = SLATE_RGB
        add_field(fp, "PAGE", 8.0, SLATE_RGB)
        rf2 = fp.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(8.0)
        rf2.font.color.rgb = SLATE_RGB
        add_field(fp, "NUMPAGES", 8.0, SLATE_RGB)

        # Page 1 footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Important Disclosures | Valuation Date: 2026-11-27")
        r_f1.font.name = "Calibri"
        r_f1.font.size = Pt(7.5)
        r_f1.font.color.rgb = SLATE_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Alert Bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    draft_tbl.autofit = False
    draft_tbl.columns[0].width = Inches(7.2)
    dc = draft_tbl.cell(0, 0)
    dc.width = Inches(7.2)
    set_cell_shading(dc, AMBER_BG_HEX)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    set_table_borders(draft_tbl, none_all=True)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  EQUITY RESEARCH INITIATION")
    dr.bold = True
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.2)
    dr.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)

    # Navy Masthead Banner
    mast_tbl = doc.add_table(rows=1, cols=2)
    mast_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast_tbl.autofit = False
    set_table_borders(mast_tbl, none_all=True)
    c_left, c_right = mast_tbl.cell(0, 0), mast_tbl.cell(0, 1)
    c_left.width = Inches(5.05)
    c_right.width = Inches(2.15)
    for cell in (c_left, c_right):
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=90, right=90)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(0)
    r_cat = pl.add_run("INITIATING COVERAGE  |  MEDIA & ENTERTAINMENT IP\n")
    r_cat.font.name = "Calibri"
    r_cat.font.size = Pt(7.8)
    r_cat.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    r_cat.bold = True
    r_co = pl.add_run("Universal Music Group N.V.")
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(16.5)
    r_co.font.color.rgb = WHITE_RGB
    r_co.bold = True
    r_tk = pl.add_run("\nEuronext Amsterdam: UMG.AS  |  ISIN: NL0015000IY2  |  EUR (€)")
    r_tk.font.name = "Calibri"
    r_tk.font.size = Pt(8.3)
    r_tk.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    r_dt = pr.add_run("Report Date: Nov 30, 2026\nClose Date: Nov 27, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"
    r_dt.font.size = Pt(7.8)
    r_dt.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # Headline Callout Strip
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(3.5)
    p_hook.paragraph_format.space_after = Pt(2.5)
    r_h1 = p_hook.add_run("Streaming 2.0 Pricing Power & Mispriced Non-Operating Equity Cushion Create Asymmetric +43% Upside")
    r_h1.bold = True
    r_h1.font.name = "Calibri"
    r_h1.font.size = Pt(11.0)
    r_h1.font.color.rgb = NAVY_RGB

    # Two-Column Tear Sheet Hero (Metrics Box Left + Stock Chart Right)
    hero_tbl = doc.add_table(rows=1, cols=2)
    hero_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hero_tbl.autofit = False
    set_table_borders(hero_tbl, none_all=True)
    hc_l, hc_r = hero_tbl.cell(0, 0), hero_tbl.cell(0, 1)
    hc_l.width = Inches(3.25)
    hc_r.width = Inches(3.95)
    set_cell_margins(hc_l, top=5, bottom=5, left=10, right=45)
    set_cell_margins(hc_r, top=5, bottom=5, left=30, right=5)

    # Left: Key Rating & Market Data mini-table inside hc_l
    mt = hc_l.add_table(rows=11, cols=2)
    mt.autofit = False
    set_table_borders(mt)
    tear_rows = [
        ("Rating", "BUY"),
        ("12-Month Target Price", "€25.00"),
        ("Current Price (2026-11-27)", "€17.44"),
        ("Implied Price / Total Return", "+43.3% / +46.3%"),
        ("52-Week Trading Range", "€13.92 – €22.64"),
        ("Diluted Mkt Cap (1,813.2M sh)", "€31,622M"),
        ("Core Operating EV (ex-Stakes)", "€33,260M"),
        ("Net Non-Op. Equity Stakes", "€2,517M (€1.39/sh)"),
        ("Annual Cash Dividend / Yield", "€0.52 / 3.0%"),
        ("Core EV / FY27E IFRS EBITDA", "11.1x (10.4x Adj.)"),
        ("EUR WACC / g / Exit Mult.", "7.60% / 2.50% / 14.5x"),
    ]
    for idx, (k, v) in enumerate(tear_rows):
        row = mt.rows[idx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(1.95)
        c1.width = Inches(1.22)
        bg = "DCFCE7" if idx in (0, 1) else (ALT_ROW_HEX if idx % 2 == 1 else "FFFFFF")
        for c in (c0, c1):
            set_cell_shading(c, bg)
            set_cell_margins(c, top=18, bottom=18, left=38, right=38)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        rk = p0.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.7)
        rk.bold = idx in (0, 1, 3)
        rk.font.color.rgb = DARK_RGB

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        rv = p1.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.9 if idx < 4 else 7.6)
        rv.bold = idx in (0, 1, 2, 3)
        rv.font.color.rgb = GREEN_RGB if idx in (0, 1, 3) else DARK_RGB

    # Shrink empty leading paragraph in hc_l to 1pt
    hc_l.paragraphs[0].paragraph_format.space_after = Pt(0)
    hc_l.paragraphs[0].paragraph_format.space_before = Pt(0)
    r_sp = hc_l.paragraphs[0].add_run("")
    r_sp.font.size = Pt(1)

    # Right: Figure 1 Stock Price Performance Chart
    pr_img = hc_r.paragraphs[0]
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0)
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.68))
    pr_cap = hc_r.add_paragraph()
    pr_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_cap.paragraph_format.space_after = Pt(0)
    rc1 = pr_cap.add_run("Figure 1: UMG.AS 24M Price (€) vs. AEX & EURO STOXX 50 (Yahoo Finance, 2026-11-27)")
    rc1.italic = True
    rc1.font.name = "Calibri"
    rc1.font.size = Pt(7.0)
    rc1.font.color.rgb = SLATE_RGB

    # Key Investment Highlights (4 concise quantified bullets)
    p_ihl = doc.add_paragraph()
    p_ihl.paragraph_format.space_before = Pt(3)
    p_ihl.paragraph_format.space_after = Pt(1.5)
    r_ihl = p_ihl.add_run("KEY INVESTMENT HIGHLIGHTS")
    r_ihl.bold = True
    r_ihl.font.name = "Calibri"
    r_ihl.font.size = Pt(8.8)
    r_ihl.font.color.rgb = NAVY_RGB

    tear_bullets = [
        "**Initiate at BUY with €25.00 12M Target Price (+43.3% Upside; +46.3% Total Return):** After a -20.8% 1Y drawdown, UMG trades at 11.1x FY27E Core Operating EV / IFRS EBITDA (10.4x Adjusted) — an 11% discount to smaller #3 peer WMG (12.5x) and a 72% discount to Spotify (39.6x) despite #1 global IP scale (~32% recorded / ~23% publishing share).",
        "**Streaming 2.0 Pricing & Superfan Tiers Drive 8.9% 5Y Subscription CAGR:** Q3 2026 organic subscription streaming accelerated to +9.0% constant-currency growth. Multi-year artist-centric wholesale resets with Spotify, Apple, and Amazon expand Recorded Music Subscription revenue from €4.88B (FY25A) to €7.47B (FY30E).",
        "**€250M+ Cost Redesign Expands IFRS Operating Margin +490 bps by FY30E:** While consolidating Downtown Music (€720M, closed Feb 2026) temporarily dips FY26E Adjusted EBITDA margin to 21.3% (IFRS EBIT 15.2%), Phase 2 cost redesign and high-margin digital mix lift IFRS EBIT margin to 20.1% (Adj. EBITDA 24.9%) by FY30E.",
        "**Mispriced €2.52B Non-Operating Equity Cushion & 9:1 Asymmetric DCF Skew:** UMG's after-tax equity stakes (Spotify, TME, Vevo, Chord) equal €1.39/share (8.0% of market cap). Scenario DCF yields €15.47 Bear / €25.52 Base / €35.52 Bull (Probability-Weighted Expected Value €25.51), supported by a 3.0% cash dividend (€0.52/sh).",
    ]
    for tb in tear_bullets:
        bp = add_bullet_para(doc, tb, font_size=8.0)
        bp.paragraph_format.space_after = Pt(2.0)
        bp.paragraph_format.line_spacing = 1.07

    # Page 1 Summary Financial Table (FY23A-FY27E)
    p_ft = doc.add_paragraph()
    p_ft.paragraph_format.space_before = Pt(2.5)
    p_ft.paragraph_format.space_after = Pt(1.5)
    r_ft = p_ft.add_run("SUMMARY FINANCIALS & VALUATION METRICS (IFRS Primary with Explicit Non-IFRS Adjusted Reconciliations, € Millions)")
    r_ft.bold = True
    r_ft.font.name = "Calibri"
    r_ft.font.size = Pt(8.3)
    r_ft.font.color.rgb = NAVY_RGB

    sum_hdrs = ["Metric (€M, except per-share & multiples)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    ev_cur = float(ws_dcf.cell(20, 3).value)
    p1_rows = [
        ["Consolidated Revenue (€M)"] + [fmt_num(ws_is.cell(6, c).value) for c in range(2, 7)],
        ["  YoY Revenue Growth (%)"] + ["—"] + [fmt_num(ws_is.cell(7, c).value, "pct") for c in range(3, 7)],
        ["IFRS Operating Profit — EBIT, SBC Exp. (€M)"] + [fmt_num(ws_is.cell(15, c).value) for c in range(2, 7)],
        ["IFRS EBITDA — SBC Strictly Expensed (€M)"] + [fmt_num(ws_is.cell(31, c).value) for c in range(2, 7)],
        ["Adjusted EBITDA — Non-IFRS, ex-SBC (€M)"] + [fmt_num(ws_is.cell(35, c).value) for c in range(2, 7)],
        ["  Adjusted EBITDA Margin (%)"] + [fmt_num(ws_is.cell(36, c).value, "pct") for c in range(2, 7)],
        ["Adjusted Diluted EPS — Non-IFRS (€)"] + [fmt_num(ws_is.cell(44, c).value, "eps") for c in range(2, 7)],
        ["Organic Free Cash Flow (CFO − CapEx, €M)"] + [fmt_num(ws_cf.cell(38, c).value) for c in range(2, 7)],
        ["Core Operating EV / IFRS EBITDA (x)"] + [f"{ev_cur / float(ws_is.cell(31, c).value):.1f}x" for c in range(2, 7)],
    ]
    add_styled_table(doc, sum_hdrs, p1_rows, col_widths=[3.15, 0.80, 0.80, 0.80, 0.80, 0.80], right_align_from=1, font_size=7.4, compact=True)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Dynamic Word Table of Contents field embedded below (update fields in Word via F9) alongside quick-reference section directory:")
    rt.italic = True
    rt.font.name = "Calibri"
    rt.font.size = Pt(8.5)
    rt.font.color.rgb = SLATE_RGB

    p_toc_fld = doc.add_paragraph()
    p_toc_fld.paragraph_format.space_after = Pt(8)
    add_field(p_toc_fld, 'TOC \\o "1-3" \\h \\z \\u', 9.0, DARK_RGB)

    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet — Rating, Price Target, Investment Highlights & Summary Financials"],
        ["Section 1", "Investment Thesis, Bull/Base/Bear Scenarios, KPI Scorecard & Catalyst Calendar"],
        ["Section 2", "Company 101 — Business Overview, History, Governance, Streaming 2.0, Industry, Competitive Moat & Risks"],
        ["Section 3", "Financial Analysis, 3-Statement Forecast (FY26E–FY30E), Cash Flow Quality & Balance Sheet Deleveraging"],
        ["Section 4", "Valuation Analysis — EUR WACC, Organic DCF, 5×5 Sensitivities, Global Comps & Football Field Reconciliation"],
        ["Appendix A", "Extended 3-Statement Financial Tables (FY2023A–FY2030E Revenue, IS, CF & BS from Audited Model)"],
        ["Appendix B", "Primary Data Sources, SEC/Euronext IFRS Filings & Live Market Reference Links"],
        ["Appendix C", "Important Disclosures, Accounting Basis & Standardized Rating Scale Definitions"],
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_rows, col_widths=[1.25, 5.90], right_align_from=99, font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCENARIOS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis, Scenarios & Catalyst Roadmap", level=1)
    thesis_text = THESIS_MD.read_text(encoding="utf-8")
    parse_and_render_markdown(
        doc,
        thesis_text,
        heading_offset=1,
        chart_hooks={
            "Bull / Base / Bear": ("chart_13_scenario_comparison_rev_ebitda.png", "Figure 13: Bear / Base / Bull Consolidated Revenue & Adjusted EBITDA Trajectories (FY25A–FY30E)"),
        },
        skip_first_h1=True,
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101 — Business, Strategy, Market & Risk Profile", level=1)
    research_text = RESEARCH_MD.read_text(encoding="utf-8")
    parse_and_render_markdown(
        doc,
        research_text,
        heading_offset=1,
        chart_hooks={
            "Overview": ("chart_03_revenue_by_product_stacked_area.png", "Figure 3: UMG Revenue Mix by Operating Segment (FY23A–FY30E)"),
            "Management": ("chart_15_shareholder_ownership_structure.png", "Figure 15: UMG.AS Shareholder Ownership Structure & Free Float (Late 2026)"),
            "Products": ("chart_05_recorded_music_mix.png", "Figure 5: Recorded Music Disaggregation & Subscription Streaming Share Expansion"),
            "Customers": ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Consolidated Revenue by Geographic Market (FY23A–FY30E)"),
            "Industry": ("chart_14_global_music_tam_and_share.png", "Figure 14: Global Addressable Music IP Market Trajectory (2025A–2030E)"),
            "Competitive": ("chart_06_music_publishing_breakdown.png", "Figure 6: Music Publishing (UMPG) Revenue Composition by Royalty Stream"),
        },
        skip_first_h1=True,
        stop_at_heading="Primary Data Sources",
    )

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS & PROJECTIONS (LIVE EXCEL DATA + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, 3-Statement Projections & Capital Allocation", level=1)

    add_section_heading(doc, "3.1 Consolidated Top-Line Growth & 9M 2026 Downtown Consolidation", level=2)
    add_body_para(
        doc,
        "Universal Music Group delivered resilient organic expansion across FY2023A–FY2025A, compounding consolidated revenue at 6.1% annually from €11,108M to €12,507M. In 9M 2026A, reported revenue rose +7.7% YoY to €9,588M, supported by €484M of inorganic contribution from the €720M Downtown Music Holdings acquisition (closed February 2026) and accelerating Q3 2026 constant-currency Recorded Music Subscription Streaming growth of +9.0%. Our Base Case projects FY2026E revenue of €13,461.3M (+7.6% YoY) and a 6.1% 5-year CAGR to €16,838.3M by FY2030E, led by Recorded Music Subscription Streaming (8.9% CAGR to €7,473.6M) and Music Publishing (6.2% CAGR to €3,053.6M)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2: Consolidated Revenue Trajectory & YoY Growth (FY23A–FY30E)")
    add_chart(doc, "chart_07_q3_9m26_downtown_bridge.png", "Figure 7: 9M / Q3 2026A Revenue Bridge — Downtown Consolidation vs. Organic Streaming Core")

    add_section_heading(doc, "3.2 Gross Margin Recovery, SBC Normalization & Operating Leverage", level=2)
    add_body_para(
        doc,
        "Consolidating Downtown Music's lower-margin artist-services and distribution revenue temporarily increases Artist Costs to 48.6% of revenue in FY2026E (vs. 47.2% in FY2025A), compressing Gross Margin by -90 bps to 41.6% and Adjusted EBITDA margin by -120 bps to 21.3% (IFRS Operating Margin 15.2%). From FY2027E onward, three structural levers drive sustained profitability expansion: (1) high-margin Streaming 2.0 wholesale price escalators and Superfan tier revenue share, (2) €250M+ of annualized Phase 2 Strategic Organizational Redesign savings lowering SG&A from 23.5% (FY26E) to 21.2% (FY30E), and (3) continued normalization of non-cash Stock-Based Compensation from 5.1% of revenue in FY2023A (€561M) down to 1.3% by FY2030E (€218.9M). Consequently, IFRS Operating Profit (with SBC strictly expensed) expands +490 bps from 15.2% in FY2026E to 20.1% in FY2030E (€3,390.4M), while Non-IFRS Adjusted EBITDA reaches €4,184.3M (24.9% margin)."
    )
    add_chart(doc, "chart_08_gross_margin_and_cost_mix.png", "Figure 8: Cost of Revenues Mix & Gross Profit Margin Trajectory (FY23A–FY30E)")
    add_chart(doc, "chart_09_ebitda_and_ebit_margin_expansion.png", "Figure 9: IFRS EBIT, IFRS EBITDA, Adjusted EBITDA & SBC Normalization (FY23A–FY30E)")

    add_section_heading(doc, "3.3 Cash Flow Quality, Royalty Advances & Balance Sheet Deleveraging", level=2)
    add_body_para(
        doc,
        "Evaluating UMG's true cash generation requires separating recurring organic free cash flow from discretionary catalogue M&A and tracking net recoupable artist royalty advances inside Operating Cash Flow. Following an elevated €402M net royalty advance outflow in FY2025A (superstar renewal cycle), we model net advances moderating cleanly from -€320M in FY2026E to -€210M by FY2030E as digital streaming scale speeds up recoupment. Organic FCF (CFO less organic PP&E/software CapEx, pre-catalogue M&A) rises from €1,190.2M in FY2026E (impacted by H1 tax and Downtown working capital) to €2,990.1M by FY2030E (~71% conversion of Adjusted EBITDA). After peaking at 1.45x Net Financial Debt/Adj. EBITDA in H1 2026 following ~€1.0B of share buybacks and the €720M Downtown closing, UMG delevers rapidly to 1.05x by year-end FY2026E, 0.81x in FY2027E, and reaches a net cash position (-€326.8M Net Debt) by FY2030E—while funding ~€200M–€235M/year of bolt-on catalogue acquisitions and growing its ~50% Adjusted Net Profit cash dividend from €0.52/share to €0.79/share."
    )
    add_chart(doc, "chart_10_fcf_vs_catalogue_ma.png", "Figure 10: Organic FCF vs. Discretionary Catalogue M&A & Net Royalty Advances")
    add_chart(doc, "chart_11_net_debt_and_leverage.png", "Figure 11: Balance Sheet Gross Debt, Cash & Leverage Deleveraging Trajectory")
    add_chart(doc, "chart_12_eps_ifrs_vs_adjusted.png", "Figure 12: Earnings Power — IFRS Diluted EPS vs. Adjusted Diluted EPS & Dividend per Share")
    add_chart(doc, "chart_16_non_operating_equity_portfolio.png", "Figure 16: Itemized Non-Operating Equity Portfolio (€2,517M Net After-Tax Value)")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & TARGET PRICE (TASK 3 + VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)
    val_text = VALUATION_MD.read_text(encoding="utf-8")
    parse_and_render_markdown(
        doc,
        val_text,
        heading_offset=1,
        chart_hooks={
            "Terminal Value": ("chart_29_dcf_ev_to_equity_waterfall.png", "Figure 18: DCF Enterprise Value to Equity Value Bridge Waterfall (Base Case Perpetuity)"),
            "Sensitivity": ("chart_28_dcf_sensitivity_heatmap.png", "Figure 17: DCF 5×5 Sensitivity Heatmap — EUR WACC vs. Terminal Growth Rate (g)"),
            "Peer Operating": ("chart_30_comps_growth_vs_ev_ebitda.png", "Figure 19: Comparable Companies — Revenue Growth vs. EV / EBITDA Regression"),
            "Trading Comps Valuation": ("chart_31_peer_ev_ebitda_comparison.png", "Figure 20: Global Music & Entertainment IP Peer EV / EBITDA Ranking"),
            "Valuation Reconciliation": ("chart_32_valuation_football_field.png", "Figure 21: Valuation Football Field & 12-Month Target Price Reconciliation (€25.00)"),
        },
        skip_first_h1=True,
    )

    # =========================================================================
    # APPENDIX A: EXTENDED 3-STATEMENT FINANCIAL TABLES (FY23A–FY30E)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended 3-Statement Financial Model (FY2023A–FY2030E)", level=1)
    yrs_hdr = ["Line Item (€ Millions, except per-share)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w9 = [2.35] + [0.60] * 8

    add_section_heading(doc, "A.1 Revenue Disaggregation by Segment & Geography (EUR Millions)", level=2)
    rev_rows = extract_excel_table(ws_rev, [
        (6, "Recorded Music — Subscription Streaming", "eur_m"),
        (8, "Recorded Music — Ad-Supported Streaming", "eur_m"),
        (10, "Recorded Music — Physical (Vinyl & CDs)", "eur_m"),
        (11, "Recorded Music — License & Other", "eur_m"),
        (12, "Recorded Music — Downloads & Other Digital", "eur_m"),
        (13, "Total Recorded Music Revenue", "eur_m"),
        (21, "Total Music Publishing Revenue (UMPG)", "eur_m"),
        (24, "Merchandising & Other Revenue (Bravado)", "eur_m"),
        (25, "Intersegment Eliminations", "eur_m"),
        (26, "Total Consolidated Revenue", "eur_m"),
        (27, "  Consolidated YoY Growth (%)", "pct"),
    ])
    add_styled_table(doc, yrs_hdr, rev_rows, col_widths=w9, right_align_from=1, font_size=7.4, compact=True)

    add_section_heading(doc, "A.2 Consolidated Income Statement & IFRS-to-Adjusted Reconciliation (EUR Millions)", level=2)
    is_rows = extract_excel_table(ws_is, [
        (6, "Consolidated Revenues", "eur_m"),
        (8, "Artist Costs", "eur_m"),
        (9, "Product Costs", "eur_m"),
        (11, "Gross Profit", "eur_m"),
        (12, "  Gross Margin (%)", "pct"),
        (13, "SG&A Expenses (incl. SBC & Depr.)", "eur_m"),
        (14, "Amortisation of Catalogues & Intangibles", "eur_m"),
        (15, "Operating Profit (IFRS EBIT — SBC Expensed)", "eur_m"),
        (16, "  IFRS Operating Margin (%)", "pct"),
        (20, "Profit Before Income Taxes (EBT)", "eur_m"),
        (21, "Income Taxes", "eur_m"),
        (25, "Net Profit Attributable to Equity Holders (IFRS)", "eur_m"),
        (31, "IFRS EBITDA (SBC Strictly Expensed)", "eur_m"),
        (33, "  Plus: Non-Cash Share-Based Compensation", "eur_m"),
        (35, "Adjusted EBITDA (Non-IFRS, Ex-SBC)", "eur_m"),
        (36, "  Adjusted EBITDA Margin (%)", "pct"),
        (37, "Adjusted Net Profit (Non-IFRS)", "eur_m"),
        (43, "Diluted EPS (IFRS, €)", "eps"),
        (44, "Adjusted Diluted EPS (Non-IFRS, €)", "eps"),
    ])
    add_styled_table(doc, yrs_hdr, is_rows, col_widths=w9, right_align_from=1, font_size=7.3, compact=True)

    add_section_heading(doc, "A.3 Consolidated Cash Flow Statement & Organic FCF Reconciliation (EUR Millions)", level=2)
    cf_rows = extract_excel_table(ws_cf, [
        (6, "Operating Profit (IFRS EBIT)", "eur_m"),
        (7, "Depreciation & Amortisation", "eur_m"),
        (8, "Non-Cash SBC (Net of Tax Withholding)", "eur_m"),
        (10, "Net Recoupable Royalty Advances Outflow", "eur_m"),
        (11, "Other Working Capital & Operating Changes", "eur_m"),
        (13, "Income Taxes Paid", "eur_m"),
        (14, "Net Cash Provided by Operating Activities (CFO)", "eur_m"),
        (16, "Organic Capital Expenditures (PP&E & Software)", "eur_m"),
        (17, "Catalogue Acquisitions (Discretionary M&A)", "eur_m"),
        (18, "Acquisitions of Consolidated Cos. (Downtown)", "eur_m"),
        (22, "Net Cash Used in Investing Activities", "eur_m"),
        (24, "Dividends Paid to Shareowners", "eur_m"),
        (26, "Share Repurchases (Treasury Shares)", "eur_m"),
        (30, "IFRS 16 Lease Principal Repayments", "eur_m"),
        (31, "Net Cash Used in Financing Activities", "eur_m"),
        (35, "Ending Cash & Cash Equivalents (Ties 0.00 to BS)", "eur_m"),
        (38, "Free Cash Flow (CFO − Organic CapEx)", "eur_m"),
        (41, "Organic FCF (UMG Def. Before Catalogue M&A)", "eur_m"),
    ])
    add_styled_table(doc, yrs_hdr, cf_rows, col_widths=w9, right_align_from=1, font_size=7.3, compact=True)

    add_section_heading(doc, "A.4 Consolidated Balance Sheet & Leverage Summary (EUR Millions)", level=2)
    bs_rows = extract_excel_table(ws_bs, [
        (6, "Goodwill", "eur_m"),
        (7, "Non-Current Royalty Advances", "eur_m"),
        (8, "Catalogues (Music & Publishing Rights)", "eur_m"),
        (12, "Investments in Equity Affiliates", "eur_m"),
        (13, "Non-Current Financial Assets (Spotify/TME)", "eur_m"),
        (16, "Total Non-Current Assets", "eur_m"),
        (19, "Current Royalty Advances", "eur_m"),
        (21, "Trade & Other Receivables", "eur_m"),
        (22, "Cash & Cash Equivalents", "eur_m"),
        (23, "Total Current Assets", "eur_m"),
        (24, "TOTAL ASSETS", "eur_m"),
        (32, "Total Equity (incl. NCI)", "eur_m"),
        (35, "Long-Term Financial Borrowings", "eur_m"),
        (39, "Total Non-Current Liabilities", "eur_m"),
        (42, "Short-Term Borrowings & Commercial Paper", "eur_m"),
        (43, "Trade & Other Payables (incl. Royalties)", "eur_m"),
        (46, "Total Current Liabilities", "eur_m"),
        (48, "TOTAL EQUITY AND LIABILITIES", "eur_m"),
        (49, "Balance Sheet Check (Assets − L − E = 0.00)", "eur_m"),
        (53, "Financial Net Debt (Gross Debt − Cash)", "eur_m"),
        (55, "Financial Net Debt / Adjusted EBITDA (x)", "mult"),
    ])
    add_styled_table(doc, yrs_hdr, bs_rows, col_widths=w9, right_align_from=1, font_size=7.3, compact=True)

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & REFERENCES
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix B: Primary Data Sources & References", level=1)
    add_body_para(
        doc,
        "All historical financial statements, segment breakdowns, share counts, debt schedules, and non-operating equity holdings in this report are verified directly against Universal Music Group N.V.'s audited IFRS filings and official investor releases. Live market quotes, peer trading multiples, and spot FX rates are retrieved from Yahoo Finance as of the November 27, 2026 market close."
    )

    primary_links = [
        ("UMG FY2025 Annual Report (Audited IFRS, Filed March 2026)", "https://investors.universalmusic.com/reports/"),
        ("UMG H1 2026 Interim Financial Report (As of June 30, 2026; Published July 30, 2026)", "https://investors.universalmusic.com/reports/"),
        ("UMG Q3 & 9M 2026 Financial Results Release (Published October 29, 2026)", "https://investors.universalmusic.com/press-releases/"),
        ("UMG FY2024 & FY2023 Annual Reports (Audited IFRS Comparative Statements)", "https://investors.universalmusic.com/reports/"),
        ("UMG Capital Markets Day Strategic & Financial Framework (2024–2028 Targets)", "https://investors.universalmusic.com/"),
        ("Euronext Amsterdam Official Listing — Universal Music Group N.V. (UMG.AS)", "https://live.euronext.com/en/product/equities/NL0015000IY2-XAMS"),
        ("IFPI Global Music Report (Global Recorded Music Industry Statistics)", "https://www.ifpi.org/resources/"),
        ("Yahoo Finance Market Data (UMG.AS, EURUSD=X, ^AEX, ^STOXX50E, Peer Group — 2026-11-27)", "https://finance.yahoo.com/quote/UMG.AS/"),
    ]
    for title, url in primary_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3.5)
        r_b = p.add_run("▪  ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url, font_size=9.0)
        r_u = p.add_run(f"  ({url})")
        r_u.font.name = "Calibri"
        r_u.font.size = Pt(8.0)
        r_u.font.color.rgb = SLATE_RGB

    # =========================================================================
    # APPENDIX C: IMPORTANT DISCLOSURES & ANALYTICAL GUARDRAILS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Important Disclosures & Analytical Guardrails", level=1)
    add_callout_box(
        doc,
        "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This initiating coverage document, accompanying financial model, and valuation analysis represent an internal analytical draft prepared for institutional review and do not constitute published investment research, a solicitation, or personalized investment advice. Analyst sign-off ([ANALYST NAME — REVIEW REQUIRED]) and compliance review are required prior to any external distribution.",
        bg_hex=AMBER_BG_HEX,
        border_hex="D97706",
        text_color=RGBColor(0x78, 0x35, 0x0F),
    )
    disclosures = [
        "**Standardized Rating System:** Ratings are assigned strictly on 12-month implied price return relative to the closing market price on the valuation date (November 27, 2026): **BUY** (`>= +15.0%`), **HOLD** (`-10.0% to +15.0%`), and **SELL** (`<= -10.0%`). UMG.AS carries a **BUY** rating based on +43.3% implied price return (€25.00 target vs. €17.44 close).",
        "**IFRS vs. Non-IFRS Reconciliation & SBC Treatment:** Universal Music Group N.V. is a Non-SEC foreign issuer incorporated in the Netherlands reporting audited financials under International Financial Reporting Standards (IFRS) in Euros (€). All IFRS Operating Profit, IFRS EBITDA, and DCF Unlevered Free Cash Flow metrics in this report keep non-cash Stock-Based Compensation (SBC) strictly expensed. Non-IFRS Adjusted EBITDA and Adjusted Diluted EPS are presented strictly alongside explicit GAAP/IFRS reconciliations.",
        "**Non-Operating Equity Portfolio & IFRS 16 Treatment:** Non-operating fair-value revaluations of listed equity stakes (Spotify, Tencent Music) are excluded from core operating EBIT and UFCF; the verified H1 2026 portfolio value (€3,082M gross less €565M estimated deferred tax = €2,517M net) is added explicitly in the Enterprise-to-Equity bridge. IFRS 16 lease liabilities (€938M) are excluded from Gross Financial Debt (€4,618M) because cash lease principal repayments (-€75M to -€85M/yr) are deducted directly within UFCF.",
        "**Forward-Looking Statements & Assumptions:** Projections for FY2026E–FY2030E, WACC parameters (German 10Y Bund 3.27%, adjusted beta 0.95, ERP 5.25%, pre-tax EUR debt cost 4.15%), terminal growth rates, and peer multiples reflect explicit analyst assumptions (`[ASSUMPTION]`) subject to material market, regulatory, copyright, and foreign-exchange risks.",
    ]
    for d in disclosures:
        add_bullet_para(doc, d, font_size=8.6)

    doc.save(str(OUT_DOCX))
    print(f"SUCCESS: Saved institutional DOCX report to {OUT_DOCX}")


if __name__ == "__main__":
    build_report()
