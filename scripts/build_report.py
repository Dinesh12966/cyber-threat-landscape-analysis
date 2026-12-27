"""
Build the formatted Cyber Threat Landscape Analysis and Strategic Planning
Report (.docx) with dynamic internal bookmarks, verified TOC page numbers,
styled executive tables, threat profile cards, callout boxes, and embedded
300-DPI figures.
"""

import json
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path(__file__).resolve().parent.parent
CHARTS_DIR = ROOT / "charts"
OUT_DOCX = ROOT / "Cyber_Threat_Landscape_Analysis_and_Strategic_Plan.docx"
TOC_MAP_PATH = ROOT / "scripts" / "toc_pages.json"

# Color palette
HEX_NAVY = "0F172A"
HEX_DARK_SLATE = "1E293B"
HEX_SLATE = "475569"
HEX_MUTED = "64748B"
HEX_BORDER = "CBD5E1"
HEX_BG_ALT = "F8FAFC"
HEX_BG_BLUE = "EFF6FF"
HEX_BG_RED = "FEF2F2"
HEX_BG_AMBER = "FFFBEB"
HEX_BG_TEAL = "F0FDFA"

HEX_BLUE = "1D4ED8"
HEX_TEAL = "0D9488"
HEX_CRIMSON = "DC2626"
HEX_ORANGE = "EA580C"
HEX_AMBER = "D97706"
HEX_GREEN = "15803D"

RGB_NAVY = RGBColor(0x0F, 0x17, 0x2A)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_SLATE = RGBColor(0x47, 0x55, 0x69)
RGB_MUTED = RGBColor(0x64, 0x74, 0x8B)
RGB_BLUE = RGBColor(0x1D, 0x4E, 0xD8)
RGB_TEAL = RGBColor(0x0D, 0x94, 0x88)
RGB_CRIMSON = RGBColor(0xDC, 0x26, 0x26)
RGB_ORANGE = RGBColor(0xEA, 0x58, 0x0C)
RGB_GREEN = RGBColor(0x15, 0x80, 0x3D)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def load_page_map():
    if TOC_MAP_PATH.exists():
        return json.loads(TOC_MAP_PATH.read_text(encoding="utf-8"))
    return {}


# ---------------------------------------------------------------------------
# XML Helpers
# ---------------------------------------------------------------------------
_BOOKMARK_ID = 1


def add_bookmark(paragraph, name: str):
    """Wrap paragraph content in a Word bookmark for internal TOC hyperlinks."""
    global _BOOKMARK_ID
    bid = str(_BOOKMARK_ID)
    _BOOKMARK_ID += 1
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), bid)
    bm_start.set(qn("w:name"), name)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), bid)
    p_elem = paragraph._p
    p_elem.insert(0, bm_start)
    p_elem.append(bm_end)


def add_internal_hyperlink(paragraph, anchor: str, text: str, font_size=10,
                           bold=False, color_hex=HEX_DARK_SLATE):
    """Add an internal clickable Word hyperlink pointing to a bookmark."""
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("w:anchor"), anchor)
    hyperlink.set(qn("w:history"), "1")

    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    rPr.append(szCs)

    if bold:
        rPr.append(OxmlElement("w:b"))

    col = OxmlElement("w:color")
    col.set(qn("w:val"), color_hex)
    rPr.append(col)

    run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_field(paragraph, field_name: str, font_size=9, color_hex=HEX_MUTED):
    """Insert a dynamic Word field such as PAGE or NUMPAGES."""
    for kind, content in [("begin", None), ("instr", f" {field_name} "), ("separate", None), ("text", "1"), ("end", None)]:
        run = paragraph.add_run()
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor.from_string(color_hex)
        if kind in ("begin", "separate", "end"):
            fldChar = OxmlElement("w:fldChar")
            fldChar.set(qn("w:fldCharType"), kind)
            run._r.append(fldChar)
        elif kind == "instr":
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = content
            run._r.append(instr)
        else:
            run.text = content


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=90, bottom=90, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side, spec in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        if spec is None:
            continue
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), spec.get("val", "single"))
        el.set(qn("w:sz"), str(spec.get("sz", 4)))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), spec.get("color", HEX_BORDER))
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(table, color=HEX_BORDER, sz=4):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="E2E8F0"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_p_bottom_border(paragraph, color=HEX_BLUE, sz=12):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


# ---------------------------------------------------------------------------
# Document Styling Helpers
# ---------------------------------------------------------------------------
def configure_document(doc: Document):
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.78)
    sec.bottom_margin = Inches(0.78)
    sec.left_margin = Inches(0.78)
    sec.right_margin = Inches(0.78)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGB_DARK
    normal.paragraph_format.line_spacing = 1.18
    normal.paragraph_format.space_after = Pt(6)

    # Running header (pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.paragraph_format.space_after = Pt(4)
    hp.paragraph_format.tab_stops.add_tab_stop(Inches(6.94), WD_TAB_ALIGNMENT.RIGHT)
    add_p_bottom_border(hp, color=HEX_BORDER, sz=6)
    r1 = hp.add_run("CYBER THREAT LANDSCAPE ANALYSIS & STRATEGIC PLAN (2025–2026)")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.5)
    r1.font.bold = True
    r1.font.color.rgb = RGB_SLATE
    r2 = hp.add_run("\tTLP:CLEAR  |  EXECUTIVE SECURITY REPORT")
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.5)
    r2.font.bold = True
    r2.font.color.rgb = RGB_BLUE

    # Running footer (pages 2+)
    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.paragraph_format.space_before = Pt(4)
    fp.paragraph_format.tab_stops.add_tab_stop(Inches(6.94), WD_TAB_ALIGNMENT.RIGHT)
    pPr = fp._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="4" w:color="{HEX_BORDER}"/>'
        f'</w:pBdr>'
    ))
    fr1 = fp.add_run("Cyber Security Analyst Deliverable  •  Risk Assessment & Strategic Mitigation Roadmap\tPage ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(8.5)
    fr1.font.color.rgb = RGB_MUTED
    add_field(fp, "PAGE", font_size=8.5, color_hex=HEX_MUTED)
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(8.5)
    fr2.font.color.rgb = RGB_MUTED
    add_field(fp, "NUMPAGES", font_size=8.5, color_hex=HEX_MUTED)


def add_h1(doc: Document, title: str, anchor: str, page_break=True):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_with_next = True
    add_p_bottom_border(p, color=HEX_BLUE, sz=14)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(16.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    add_bookmark(p, anchor)
    return p


def add_h2(doc: Document, title: str, anchor: str, page_break=False):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.space_before = Pt(12 if not page_break else 4)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    add_bookmark(p, anchor)
    return p


def add_h3(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc: Document, text: str, bold_prefix: str = None, space_after: float = 5.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(10.1)
        rb.font.bold = True
        rb.font.color.rgb = RGB_NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.1)
    r.font.color.rgb = RGB_DARK
    return p


def add_bullet(doc: Document, lead: str, text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.15
    if lead:
        rl = p.add_run(lead)
        rl.font.name = "Calibri"
        rl.font.size = Pt(10.0)
        rl.font.bold = True
        rl.font.color.rgb = RGB_NAVY
    rt = p.add_run(text)
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.0)
    rt.font.color.rgb = RGB_DARK
    return p


def add_callout(doc: Document, title: str, body: str, accent_hex=HEX_BLUE, bg_hex=HEX_BG_BLUE, pad_v: int = 95, trail_pt: float = 3.0):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.94)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=pad_v, bottom=pad_v, left=150, right=130)
    set_cell_borders(
        cell,
        left={"val": "single", "sz": 24, "color": accent_hex},
        top={"val": "single", "sz": 4, "color": HEX_BORDER},
        bottom={"val": "single", "sz": 4, "color": HEX_BORDER},
        right={"val": "single", "sz": 4, "color": HEX_BORDER},
    )
    prevent_row_split(tbl.rows[0])

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.5)
    rt.font.bold = True
    rt.font.color.rgb = RGBColor.from_string(accent_hex)

    pb = cell.add_paragraph()
    pb.paragraph_format.space_after = Pt(0)
    pb.paragraph_format.line_spacing = 1.15
    rb = pb.add_run(body)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.8)
    rb.font.color.rgb = RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(trail_pt)


def add_threat_card(doc: Document, tid: str, rating: str, score_str: str,
                    assets: str, ttps: str, trend: str, accent_hex: str, bg_hex: str):
    tbl = doc.add_table(rows=2, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    widths = [Inches(1.15), Inches(1.55), Inches(2.24), Inches(2.00)]
    headers = ["THREAT ID", "INHERENT RISK", "PRIMARY TARGETS", "DOMINANT ATT&CK / ATLAS"]
    values = [f"{tid}  ({rating})", score_str, assets, ttps]

    for row_idx in range(2):
        prevent_row_split(tbl.rows[row_idx])
        for col_idx in range(4):
            c = tbl.cell(row_idx, col_idx)
            c.width = widths[col_idx]
            set_cell_margins(c, top=70, bottom=70, left=100, right=100)
            if row_idx == 0:
                set_cell_shading(c, HEX_NAVY)
                set_cell_borders(c,
                                 top={"val": "single", "sz": 6, "color": HEX_NAVY},
                                 left={"val": "single", "sz": 18 if col_idx == 0 else 4, "color": accent_hex if col_idx == 0 else HEX_NAVY},
                                 right={"val": "single", "sz": 4, "color": HEX_NAVY},
                                 bottom={"val": "single", "sz": 4, "color": HEX_NAVY})
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(headers[col_idx])
                r.font.name = "Calibri"
                r.font.size = Pt(8.2)
                r.font.bold = True
                r.font.color.rgb = RGB_WHITE
            else:
                set_cell_shading(c, bg_hex)
                set_cell_borders(c,
                                 bottom={"val": "single", "sz": 6, "color": HEX_BORDER},
                                 left={"val": "single", "sz": 18 if col_idx == 0 else 4, "color": accent_hex if col_idx == 0 else HEX_BORDER},
                                 right={"val": "single", "sz": 4, "color": HEX_BORDER})
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(values[col_idx])
                r.font.name = "Calibri"
                r.font.size = Pt(9.2)
                r.font.bold = (col_idx in (0, 1))
                r.font.color.rgb = RGBColor.from_string(accent_hex) if col_idx == 0 else RGB_DARK

    pt = doc.add_paragraph()
    pt.paragraph_format.space_before = Pt(3)
    pt.paragraph_format.space_after = Pt(4)
    rt1 = pt.add_run("Empirical Velocity & Signal: ")
    rt1.font.name = "Calibri"
    rt1.font.size = Pt(9.5)
    rt1.font.bold = True
    rt1.font.color.rgb = RGB_SLATE
    rt2 = pt.add_run(trend)
    rt2.font.name = "Calibri"
    rt2.font.size = Pt(9.5)
    rt2.font.italic = True
    rt2.font.color.rgb = RGB_SLATE


def add_styled_table(doc: Document, headers: list, rows: list, col_widths: list,
                     caption: str = None, anchor: str = None, font_size: float = 8.8, cell_pad_v: int = 60, cap_before: float = 8, trailing_space: bool = True):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(cap_before)
        pc.paragraph_format.space_after = Pt(4)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.8)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY
        if anchor:
            add_bookmark(pc, anchor)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=85, bottom=85, left=95, right=95)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.08
        r = p.add_run(h_text)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        bg = HEX_BG_ALT if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=90, right=90)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            text_str = str(val)
            r = p.add_run(text_str)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            # Highlight risk levels visually
            upper = text_str.upper()
            if "CRITICAL" in upper and len(text_str) < 28:
                r.font.bold = True
                r.font.color.rgb = RGB_CRIMSON
            elif ("HIGH" in upper or "P0" == upper.strip()) and len(text_str) < 24:
                r.font.bold = True
                r.font.color.rgb = RGB_ORANGE
            elif "MEDIUM" in upper and len(text_str) < 24:
                r.font.bold = True
                r.font.color.rgb = RGBColor(0xB4, 0x53, 0x09)
            elif "LOW" in upper and len(text_str) < 20:
                r.font.bold = True
                r.font.color.rgb = RGB_GREEN
            elif j == 0:
                r.font.bold = True
                r.font.color.rgb = RGB_NAVY
            else:
                r.font.color.rgb = RGB_DARK

    if trailing_space:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc: Document, filename: str, caption: str, anchor: str, width_in: float = 6.9):
    img_path = CHARTS_DIR / filename
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.2)
    rc.font.bold = True
    rc.font.italic = True
    rc.font.color.rgb = RGB_SLATE
    add_bookmark(p_cap, anchor)


# ---------------------------------------------------------------------------
# Cover Page & TOC
# ---------------------------------------------------------------------------
def build_cover_page(doc: Document):
    # Top Banner Card
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    c = banner.cell(0, 0)
    c.width = Inches(6.94)
    set_cell_shading(c, HEX_NAVY)
    set_cell_margins(c, top=260, bottom=260, left=240, right=240)
    set_cell_borders(c, bottom={"val": "single", "sz": 36, "color": HEX_TEAL})
    prevent_row_split(banner.rows[0])

    p_tag = c.paragraphs[0]
    p_tag.paragraph_format.space_after = Pt(12)
    rt = p_tag.add_run("TLP:CLEAR   •   GLOBAL CYBER THREAT INTELLIGENCE & STRATEGIC RISK PLANNING")
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = RGBColor(0x5E, 0xEA, 0xD4)

    p_title = c.add_paragraph()
    p_title.paragraph_format.space_after = Pt(10)
    r_title = p_title.add_run("Cyber Threat Landscape Analysis\nand Strategic Mitigation Plan")
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(26)
    r_title.font.bold = True
    r_title.font.color.rgb = RGB_WHITE

    p_sub = c.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(4)
    r_sub = p_sub.add_run(
        "An Empirical Assessment of Global Adversary Tactics, Edge & Identity Exploitation, "
        "AI-Enabled Threats, Supply Chain Compromise, and a NIST CSF 2.0 / Zero Trust Strategic Roadmap"
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(12)
    r_sub.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_after = Pt(14)

    # Headline Telemetry Strip (4 KPI tiles)
    kpi_tbl = doc.add_table(rows=2, cols=4)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpi_tbl.autofit = False
    kpi_vals = ["31%", "29 min", "$4.99M", "48%"]
    kpi_lbls = [
        "Vulnerability Exploitation\n(#1 Initial Access, DBIR 2026)",
        "Avg. eCrime Breakout Time\n(CrowdStrike 2026 Report)",
        "Global Avg. Breach Cost\n(+12% YoY, IBM 2026)",
        "Breaches Involving\nRansomware (DBIR 2026)",
    ]
    kpi_cols = [HEX_CRIMSON, HEX_ORANGE, HEX_BLUE, HEX_AMBER]
    for idx in range(4):
        c0 = kpi_tbl.cell(0, idx)
        c1 = kpi_tbl.cell(1, idx)
        c0.width = Inches(1.735)
        c1.width = Inches(1.735)
        set_cell_shading(c0, HEX_BG_ALT)
        set_cell_shading(c1, HEX_BG_ALT)
        set_cell_margins(c0, top=110, bottom=20, left=80, right=80)
        set_cell_margins(c1, top=10, bottom=110, left=80, right=80)
        set_cell_borders(c0,
                         top={"val": "single", "sz": 18, "color": kpi_cols[idx]},
                         left={"val": "single", "sz": 4, "color": HEX_BORDER},
                         right={"val": "single", "sz": 4, "color": HEX_BORDER})
        set_cell_borders(c1,
                         bottom={"val": "single", "sz": 6, "color": HEX_BORDER},
                         left={"val": "single", "sz": 4, "color": HEX_BORDER},
                         right={"val": "single", "sz": 4, "color": HEX_BORDER})
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        rv = p0.add_run(kpi_vals[idx])
        rv.font.name = "Calibri"
        rv.font.size = Pt(20)
        rv.font.bold = True
        rv.font.color.rgb = RGBColor.from_string(kpi_cols[idx])

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.08
        rl = p1.add_run(kpi_lbls[idx])
        rl.font.name = "Calibri"
        rl.font.size = Pt(8.5)
        rl.font.color.rgb = RGB_SLATE
    prevent_row_split(kpi_tbl.rows[0])
    prevent_row_split(kpi_tbl.rows[1])

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_after = Pt(18)

    # Executive Scope & Analytical Basis Box
    add_callout(
        doc,
        "Assessment Scope & Analytical Methodology",
        "Prepared from the perspective of a Lead Cyber Security Analyst, this report synthesizes empirical 2025–2026 "
        "threat intelligence from the Verizon DBIR, IBM/Ponemon Cost of a Data Breach, CrowdStrike Global Threat Report, "
        "ENISA Threat Landscape, CISA KEV & BOD 26-04 advisories, FBI IC3 Annual Reports, Sophos, Coveware, Dragos, "
        "Sonatype, and OWASP LLM Top 10 (2025). Risks are scored under NIST SP 800-30 Rev. 1 and mitigated via an "
        "actionable 12-month roadmap aligned with NIST CSF 2.0, CISA ZTMM v2.0, and NIST PQC FIPS 203/204/205.",
        accent_hex=HEX_BLUE,
        bg_hex=HEX_BG_BLUE,
    )

    sp3 = doc.add_paragraph()
    sp3.paragraph_format.space_after = Pt(22)

    # Document Metadata Grid at bottom of Cover
    meta_rows = [
        ("Document Title", "Week 1 Deliverable: Cyber Threat Landscape Analysis and Strategic Planning Report"),
        ("Prepared By", "Cyber Security Analyst — Threat Intelligence & Enterprise Risk Strategy"),
        ("Target Audience", "Chief Information Security Officer (CISO), Executive Leadership, Security Architecture & SOC Teams"),
        ("Intelligence Window", "2025 – 2026 Global Telemetry (Report Date: December 27, 2026)"),
        ("Frameworks Referenced", "NIST CSF 2.0, NIST SP 800-30, CISA ZTMM v2.0, MITRE ATT&CK & ATLAS, OWASP LLM Top 10 (2025), NIST FIPS 203/204/205"),
        ("Classification & Version", "TLP:CLEAR  |  Version 1.0 (Final Formatted Report)"),
    ]
    meta_tbl = doc.add_table(rows=len(meta_rows), cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.autofit = False
    set_table_borders(meta_tbl, color=HEX_BORDER, sz=4)
    for idx, (k, v) in enumerate(meta_rows):
        row = meta_tbl.rows[idx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(1.95)
        c1.width = Inches(4.99)
        set_cell_shading(c0, HEX_BG_ALT)
        set_cell_shading(c1, "FFFFFF")
        set_cell_margins(c0, top=75, bottom=75, left=100, right=100)
        set_cell_margins(c1, top=75, bottom=75, left=100, right=100)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.2)
        r0.font.bold = True
        r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v)
        r1.font.name = "Calibri"
        r1.font.size = Pt(9.2)
        r1.font.color.rgb = RGB_DARK


def build_toc_page(doc: Document, page_map: dict):
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.page_break_before = True
    p_hdr.paragraph_format.space_after = Pt(8)
    p_hdr.paragraph_format.keep_with_next = True
    add_p_bottom_border(p_hdr, color=HEX_BLUE, sz=14)
    r = p_hdr.add_run("Table of Contents")
    r.font.name = "Calibri"
    r.font.size = Pt(16.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    toc_entries = [
        ("1. Executive Summary", "sec1", 0),
        ("2. Introduction to the Global Cyber Threat Landscape (2025–2026)", "sec2", 0),
        ("    2.1 Macro Structural Shifts & Adversary Velocity", "sec2_1", 1),
        ("    2.2 Economic Impact & Regulatory Mandate Escalation", "sec2_2", 1),
        ("3. In-Depth Analysis of Seven Major Cyber Threats", "sec3", 0),
        ("    3.1 T1: Ransomware-as-a-Service (RaaS) & Multi-Extortion Campaigns", "sec3_1", 1),
        ("    3.2 T2: Zero-Day & Perimeter Edge Appliance Exploitation", "sec3_2", 1),
        ("    3.3 T3: Cloud Identity Compromise, Session Hijacking & NHI Abuse", "sec3_3", 1),
        ("    3.4 T4: AI-Powered Attacks, Deepfakes & Adversarial LLM Threats", "sec3_4", 1),
        ("    3.5 T5: Software Supply Chain & CI/CD Pipeline Poisoning", "sec3_5", 1),
        ("    3.6 T6: Nation-State APTs & Critical Infrastructure (OT/ICS) Disruption", "sec3_6", 1),
        ("    3.7 T7: Post-Quantum 'Harvest Now, Decrypt Later' (HNDL) Risk", "sec3_7", 1),
        ("4. Risk Assessment Methodology & Comparative Risk Matrix", "sec4", 0),
        ("    4.1 Quantitative Risk Scoring Criteria (NIST SP 800-30)", "sec4_1", 1),
        ("    4.2 Consolidated Enterprise Threat Risk Register", "sec4_2", 1),
        ("5. Strategic Risk Management & Threat Prevention Plan", "sec5", 0),
        ("    5.1 Architectural Alignment: NIST CSF 2.0 & CISA ZTMM v2.0", "sec5_1", 1),
        ("    5.2 Seven Core Strategic Initiatives & Actionable Controls", "sec5_2", 1),
        ("6. Phased Implementation Roadmap, Action Plan & Governance KPIs", "sec6", 0),
        ("    6.1 12-Month Four-Phase Execution Matrix", "sec6_1", 1),
        ("    6.2 Executive KRI / KPI Performance Scorecard", "sec6_2", 1),
        ("7. Conclusion", "sec7", 0),
        ("8. References & Authoritative Sources", "sec8", 0),
    ]

    toc_tbl = doc.add_table(rows=len(toc_entries), cols=2)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    toc_tbl.autofit = False
    for idx, (label, anchor, level) in enumerate(toc_entries):
        row = toc_tbl.rows[idx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(6.24)
        c1.width = Inches(0.70)
        set_cell_margins(c0, top=46 if level == 0 else 32, bottom=46 if level == 0 else 32, left=60, right=60)
        set_cell_margins(c1, top=46 if level == 0 else 32, bottom=46 if level == 0 else 32, left=40, right=60)
        if level == 0:
            set_cell_shading(c0, HEX_BG_ALT)
            set_cell_shading(c1, HEX_BG_ALT)
        set_cell_borders(c0, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        set_cell_borders(c1, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(
            p0, anchor, label,
            font_size=10.0 if level == 0 else 9.3,
            bold=(level == 0),
            color_hex=HEX_NAVY if level == 0 else HEX_DARK_SLATE,
        )

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        pg_num = str(page_map.get(anchor, "—"))
        add_internal_hyperlink(
            p1, anchor, pg_num,
            font_size=9.8 if level == 0 else 9.2,
            bold=(level == 0),
            color_hex=HEX_BLUE if level == 0 else HEX_SLATE,
        )

    # List of Figures & Key Tables on Page 3 with Acronym Glossary
    p_fig_hdr = doc.add_paragraph()
    p_fig_hdr.paragraph_format.page_break_before = True
    p_fig_hdr.paragraph_format.space_before = Pt(4)
    p_fig_hdr.paragraph_format.space_after = Pt(6)
    p_fig_hdr.paragraph_format.keep_with_next = True
    add_p_bottom_border(p_fig_hdr, color=HEX_TEAL, sz=12)
    rf = p_fig_hdr.add_run("List of Figures & Analytical Tables")
    rf.font.name = "Calibri"
    rf.font.size = Pt(15.0)
    rf.font.bold = True
    rf.font.color.rgb = RGB_NAVY

    visual_entries = [
        ("Figure 1: Global Threat Dynamics — Initial Access Shift & Defender Velocity Gap (2025–2026)", "fig1"),
        ("Figure 2: Cyber Threat Economics & Enterprise Control-Gap Telemetry (2025–2026)", "fig2"),
        ("Figure 3: Quantitative Cyber Risk Assessment — 5×5 Matrix & Strategic Control Impact", "fig3"),
        ("Figure 4: Integrated Strategic Cyber Defense Architecture (NIST CSF 2.0 & CISA ZTMM v2.0)", "fig4"),
        ("Figure 5: 12-Month Phased Strategic Execution Roadmap & Risk Reduction Trajectory", "fig5"),
        ("Table 1: Headline Global Cyber Risk Telemetry Summary (2025–2026)", "tbl1"),
        ("Table 2: OWASP Top 10 for LLM Applications (2025) Mapped to MITRE ATLAS TTPs", "tbl2"),
        ("Table 3: NIST SP 800-30 Likelihood & Impact Scoring Criteria", "tbl3"),
        ("Table 4: Consolidated Enterprise Threat Risk Register (Inherent vs. Residual Risk)", "tbl4"),
        ("Table 5: Phased 12-Month Strategic Action Plan & Ownership Matrix", "tbl5"),
        ("Table 6: Strategic Governance KPI & KRI Target Scorecard", "tbl6"),
    ]
    vtbl = doc.add_table(rows=len(visual_entries), cols=2)
    vtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    vtbl.autofit = False
    for idx, (label, anchor) in enumerate(visual_entries):
        row = vtbl.rows[idx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(6.24)
        c1.width = Inches(0.70)
        set_cell_margins(c0, top=36, bottom=36, left=60, right=60)
        set_cell_margins(c1, top=36, bottom=36, left=40, right=60)
        set_cell_borders(c0, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        set_cell_borders(c1, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(p0, anchor, label, font_size=9.3, bold=False, color_hex=HEX_DARK_SLATE)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(p1, anchor, str(page_map.get(anchor, "—")), font_size=9.3, bold=False, color_hex=HEX_TEAL)

    # Concise Acronym & Framework Glossary on Page 3
    p_acr = doc.add_paragraph()
    p_acr.paragraph_format.space_before = Pt(14)
    p_acr.paragraph_format.space_after = Pt(6)
    p_acr.paragraph_format.keep_with_next = True
    add_p_bottom_border(p_acr, color=HEX_BLUE, sz=10)
    ra = p_acr.add_run("Key Acronyms & Standards Reference")
    ra.font.name = "Calibri"
    ra.font.size = Pt(12.5)
    ra.font.bold = True
    ra.font.color.rgb = RGB_NAVY

    add_styled_table(
        doc,
        headers=["Acronym", "Full Term & Context", "Acronym", "Full Term & Context"],
        rows=[
            ["AiTM", "Adversary-in-the-Middle (Session Proxy Phishing)", "KEV", "CISA Known Exploited Vulnerabilities Catalog"],
            ["ATLAS", "MITRE Adversarial Threat Landscape for AI Systems", "LotL", "Living off the Land (Native Admin Binary Abuse)"],
            ["BEC", "Business Email Compromise (Executive Fraud)", "ML-KEM / DSA", "NIST FIPS 203 / 204 Post-Quantum Standards"],
            ["CAE / ITDR", "Continuous Access Evaluation / Identity Threat Detection", "NHI", "Non-Human Identity (API Keys, Bots, AI Agents)"],
            ["CBOM / SBOM", "Cryptographic / Software Bill of Materials", "NDR / SOAR", "Network Detection & Response / Security Orchestration"],
            ["CRQC / HNDL", "Quantum Computer / Harvest Now, Decrypt Later", "RaaS", "Ransomware-as-a-Service (Multi-Extortion Syndicate)"],
            ["EASM / CTEM", "External Attack Surface / Continuous Threat Exposure Mgmt", "SLSA / SSDF", "Supply-Chain Levels / NIST Secure Software Dev Framework"],
            ["EPSS", "Exploit Prediction Scoring System (FIRST)", "ZTMM v2.0", "CISA Zero Trust Maturity Model Version 2.0"],
        ],
        col_widths=[0.90, 2.57, 0.90, 2.57],
        font_size=8.2,
        trailing_space=False,
    )


# ---------------------------------------------------------------------------
# Report Content Sections
# ---------------------------------------------------------------------------
def build_content(doc: Document):
    # =======================================================================
    # SECTION 1: EXECUTIVE SUMMARY
    # =======================================================================
    add_h1(doc, "1. Executive Summary", "sec1", page_break=True)

    add_body(
        doc,
        "Between 2025 and late 2026, the global cyber threat landscape crossed a structural inflection point. "
        "For nearly two decades, credential theft and social engineering dominated initial enterprise compromise; "
        "however, the Verizon 2026 Data Breach Investigations Report (DBIR) documents a historic reversal in which "
        "software vulnerability exploitation surged 55% year-over-year to become the #1 initial access vector at 31% of all breaches. "
        "Simultaneously, adversary operational speed has compressed past human response thresholds: the CrowdStrike 2026 Global "
        "Threat Report records an average eCrime lateral breakout time of just 29 minutes (with a fastest observed breakout of 27 seconds), "
        "fueled by an 89% surge in AI-enabled adversary operations and 82% malware-free intrusion detections.",
        space_after=4.0,
    )

    add_body(
        doc,
        "Against this acceleration, enterprise remediation capacity has deteriorated. Median remediation time for CISA Known Exploited "
        "Vulnerabilities (KEVs) lengthened from 32 days in 2025 to 43 days in 2026, while full KEV remediation compliance fell from 38% to 26%. "
        "This creates a 2,135x velocity asymmetry between attacker lateral movement and defender patch cycles. Financial consequences have "
        "escalated accordingly: IBM and Ponemon report the 2026 global average data breach cost reaching a record $4.99 million (+12% YoY, "
        "with U.S. breaches averaging $11.50 million), while AI-enabled breaches average $6.00 million and Shadow AI compromises average $5.39 million. "
        "The FBI Internet Crime Complaint Center (IC3) likewise recorded over 1 million annual complaints and approximately $20.9 billion in reported "
        "2025 cybercrime losses, including $3.05 billion from Business Email Compromise (BEC).",
        space_after=4.0,
    )

    add_callout(
        doc,
        "Strategic Imperative for Executive Leadership",
        "Traditional perimeter-centric defense and 30-to-45-day manual patching cadences are mathematically obsolete against 29-minute breakout "
        "windows, memory-resident edge zero-days, self-propagating package worms, and session-hijacking identity proxies. Mitigating these risks "
        "requires shifting to a NIST CSF 2.0 and CISA Zero Trust Maturity Model (ZTMM v2.0) architecture anchored by seven concrete strategic pillars: "
        "(1) 72-hour KEV edge patching, (2) phishing-resistant FIDO2/WebAuthn MFA and Non-Human Identity governance, (3) 1-10-60 autonomous SOAR/NDR "
        "containment, (4) immutable 3-2-1-1-0 ransomware recovery, (5) SLSA/SBOM software supply chain verification, (6) OWASP/MITRE ATLAS AI "
        "guardrails, and (7) IT/OT segmentation alongside NIST FIPS 203/204 Post-Quantum Cryptography (PQC) migration. Full execution reduces "
        "aggregate enterprise risk exposure by 68.5% over 12 months.",
        accent_hex=HEX_TEAL,
        bg_hex=HEX_BG_TEAL,
        pad_v=65,
        trail_pt=0.0,
    )

    add_styled_table(
        doc,
        headers=["Metric / Indicator", "Observed 2025–2026 Benchmark", "Authoritative Source", "Strategic Risk Implication"],
        rows=[
            ["Vulnerability Exploitation (Initial Access)", "31% of breaches (up from 20% in 2025; +55% YoY)", "Verizon DBIR 2026", "Unpatched edge/perimeter infrastructure is now the primary entry vector."],
            ["KEV Patch Latency & Compliance", "43-day median remediation; only 26% fully patched", "Verizon DBIR 2026", "Fails CISA BOD 26-04 3-day SLA; exposes networks during active exploitation."],
            ["Adversary Lateral Breakout Time", "29 minutes average (27 seconds fastest)", "CrowdStrike 2026 GTR", "Requires automated SOAR/EDR/ITDR containment within <15 minutes."],
            ["Ransomware Breach Involvement", "48% of breaches; $1.7M avg recovery (excl. ransom)", "Verizon 2026; Sophos", "Operational downtime & pure data extortion persist despite 70–80% refusal rate."],
            ["Global Data Breach Financial Cost", "$4.99M global avg ($11.50M U.S.; $6.00M AI-enabled)", "IBM / Ponemon 2026", "AI attacks add ~$1M penalty; automation & AI defense save ~$2M per breach."],
            ["Malware-Free & MFA-Bypass Rate", "82% malware-free detections; ~60% had MFA enabled", "CrowdStrike; Obsidian", "Infostealers, AiTM proxies, and OAuth theft bypass legacy password/OTP MFA."],
            ["Software Supply Chain Incidents", "77% orgs impacted; >99% OSS malware on npm", "Docker/Omdia; Sonatype", "Self-propagating worms (Shai-Hulud) & CI/CD abuse bypass static CVE scans."],
        ],
        col_widths=[1.75, 1.75, 1.25, 2.19],
        caption="Table 1: Headline Global Cyber Risk Telemetry Summary (2025–2026)",
        anchor="tbl1",
        font_size=7.7,
        cell_pad_v=24,
        cap_before=3,
        trailing_space=False,
    )

    # =======================================================================
    # SECTION 2: INTRODUCTION TO THE THREAT LANDSCAPE
    # =======================================================================
    add_h1(doc, "2. Introduction to the Global Cyber Threat Landscape (2025–2026)", "sec2", page_break=True)
    add_h2(doc, "2.1 Macro Structural Shifts & Adversary Velocity", "sec2_1")

    add_body(
        doc,
        "Modern enterprise computing has dissolved the classical corporate network perimeter into an interconnected mesh of multi-cloud workloads, "
        "SaaS integrations, remote VPN/edge appliances, CI/CD build pipelines, Operational Technology (OT) gateways, and generative AI copilots. "
        "While digital transformation improved agility, it expanded external and identity attack surfaces faster than security operations centers (SOCs) "
        "could instrument them. Research by SecurityScorecard reveals a stark 'Confidence Paradox': 90% of IT leaders express confidence in maintaining "
        "operations during a third-party outage, yet 78% admit lacking security visibility over more than half of their vendor and open-source ecosystem."
    )

    add_body(
        doc,
        "Four converging macro-trends define the 2025–2026 global threat environment:"
    )
    add_bullet(doc, "1. Weaponization of Edge & Perimeter Infrastructure: ",
               "Firewalls, SSL-VPN gateways, and on-premises collaboration servers sit directly on the public internet, execute with elevated system privileges, "
               "and lack native Endpoint Detection and Response (EDR) agents. Both eCrime affiliates and nation-state actors prioritize zero-day and rapid "
               "n-day exploits against these devices to obtain pre-authentication foothold before patches deploy.")
    add_bullet(doc, "2. Post-Authentication Identity Warfare: ",
               "As organizations adopted basic Multi-Factor Authentication (MFA), adversaries shifted from cracking passwords to stealing active session cookies "
               "via infostealers (Lumma, RedLine, StealC), intercepting tokens via Adversary-in-the-Middle (AiTM) proxies (EvilGinx), and abusing OAuth consent "
               "grants and unmanaged Non-Human Identities (NHIs).")
    add_bullet(doc, "3. Industrialization via Generative & Agentic AI: ",
               "Artificial intelligence has acted as a dual-edged force multiplier. Adversaries increased AI-enabled operations by 89% (CrowdStrike 2026) to "
               "automate reconnaissance, deepfake voice/video impersonation, and adaptive payload generation, while simultaneously targeting enterprise LLMs "
               "with prompt injection (observed across >90 organizations) and exploiting unmonitored employee 'Shadow AI' workflows.")
    add_bullet(doc, "4. Geopolitical Pre-Positioning & Cryptographic Urgency: ",
               "State-sponsored groups—notably PRC-linked Volt Typhoon and Salt Typhoon—have pivoted from opportunistic espionage to persistent pre-positioning "
               "inside energy, water, transportation, and telecommunications backbones using Living-off-the-Land (LotL) binaries and End-of-Life (EoL) routers, "
               "while executing 'Harvest Now, Decrypt Later' (HNDL) collection ahead of cryptographically relevant quantum computers (CRQCs).")

    add_figure(
        doc,
        "fig1_initial_access_trends.png",
        "Figure 1: Shift in Breach Initial Access Vectors (2025 vs. 2026 DBIR) and the 2,135x Velocity Gap Between Adversary Breakout and Median KEV Patching.",
        "fig1",
        width_in=6.9,
    )

    add_h2(doc, "2.2 Economic Impact & Regulatory Mandate Escalation", "sec2_2")

    add_body(
        doc,
        "According to the ENISA Threat Landscape, Distributed Denial of Service (DDoS) campaigns—heavily driven by ideologically motivated hacktivists "
        "such as NoName057(16) targeting public administration and transport—represent over 51% of analyzed incident volume, though most carry low "
        "operational impact. By contrast, unauthorized system intrusions (roughly 40% of incidents) generate the overwhelming majority of catastrophic "
        "financial loss and business interruption, particularly via ransomware and supply chain compromise. Within unauthorized intrusions where initial "
        "access paths are known, ENISA attributes over 60% to software vulnerability exploitation and ~21% to misconfigurations and accidental exposures."
    )

    add_body(
        doc,
        "Economically, breach costs have reached historic highs. IBM's 2026 Cost of a Data Breach Report documents a global average breach cost of "
        "$4.99 million (up from $4.44 million in 2025), driven upward by AI-enabled threats ($6.00 million average), model inversion ($6.07 million), "
        "prompt injection ($5.89 million), and shadow AI ($5.39 million). Conversely, organizations deploying mature security AI and automation saved "
        "approximately $2.0 million per breach through faster detection and containment. Regulators have responded with strict operational timelines: "
        "CISA's Binding Operational Directive (BOD) 26-04 and complementary End-of-Support edge mandates compress federal remediation SLAs down to 3 days "
        "for exposed critical edge flaws, paralleling EU NIS2 incident-reporting mandates and SEC materiality disclosures."
    )

    add_figure(
        doc,
        "fig2_breach_economics.png",
        "Figure 2: Global Data Breach Cost Escalation by AI Attack Vector (IBM 2025–2026) and Critical Enterprise Control-Gap Benchmarks.",
        "fig2",
        width_in=6.9,
    )

    # =======================================================================
    # SECTION 3: DETAILED ANALYSIS OF SEVEN MAJOR CYBER THREATS
    # =======================================================================
    add_h1(doc, "3. In-Depth Analysis of Seven Major Cyber Threats", "sec3", page_break=True)

    add_body(
        doc,
        "To establish an empirical baseline for strategic defense planning, seven major cyber threats impacting global enterprises across IT, cloud, "
        "developer, and OT/ICS domains were researched and profiled. Each profile synthesizes observed adversary mechanics, documented CVEs and "
        "weaknesses (CWEs), MITRE ATT&CK / ATLAS mappings, and pre-mitigation Likelihood and Impact drivers."
    )

    # --- THREAT 1 ---
    add_h2(doc, "3.1 Threat 1 (T1): Ransomware-as-a-Service (RaaS) & Multi-Extortion Campaigns", "sec3_1")
    add_threat_card(
        doc, "T1", "CRITICAL", "L=5 × I=5 = 25 / 25",
        "AD Tier-0, ESXi Hypervisors, File Shares, Backups, Healthcare/Mfg",
        "TA0001 Initial Access, TA0008 Lateral Movement, TA0040 Impact (T1486, T1490)",
        "48% of all breaches (DBIR 2026); $1.7M avg recovery cost (Sophos); 70–80% payment refusal driving data-theft extortion.",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Ransomware remains the premier financially motivated disruption threat globally. Operated under an industrialized Ransomware-as-a-Service (RaaS) model—where core developers lease encryption binaries and leak portals to Initial Access Brokers (IABs) and affiliates (e.g., Qilin, Inc/Tarnished Scorpius, Akira)—modern campaigns execute triple and quadruple extortion: encrypting production servers and VMware ESXi hypervisors, exfiltrating sensitive intellectual property and PII prior to encryption, deleting Volume Shadow Copies/backups, and harassing customers or regulators.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "In the 2026 Verizon DBIR, ransomware appeared in 48% of all confirmed breaches (up from 44% in 2025). Sophos reports that 56% of attacks still successfully encrypt enterprise data, driving average non-ransom recovery costs to $1.70 million (+11% YoY), while healthcare victims endure an average of 3.87 weeks of operational disruption. Notably, as 70%–80% of victims refuse to pay ransoms (pushing median Sophos payments down toward $769,000 and Coveware medians to ~$400,000), threat actors increasingly execute 'pure data-theft extortion'—skipping noisy encryption to monetize exfiltrated files directly.", bold_prefix="Empirical Impact & Economics: ")
    add_body(doc, "RaaS affiliates exploit unpatched edge VPN/firewall CVEs, stolen credentials/session tokens (Sophos & Veeam note identity/credential paths feature in up to 79% of root-cause sequences alongside edge flaws), flat internal VLANs permitting rapid SMB/RDP lateral movement, exposed hypervisor management planes, and inadequately isolated backup repositories (MITRE ATT&CK T1486 Data Encrypted for Impact, T1490 Inhibit System Recovery, T1567 Exfiltration Over Web Service).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is rated Almost Certain (5/5) given automated IAB scanning and 48% breach prevalence. Potential Impact is Catastrophic (5/5) due to multi-week operational downtime, regulatory breach notification penalties, supply-chain ripple effects, and severe revenue loss.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 2 ---
    add_h2(doc, "3.2 Threat 2 (T2): Zero-Day & Perimeter Edge Appliance Exploitation", "sec3_2")
    add_threat_card(
        doc, "T2", "CRITICAL", "L=5 × I=4 = 20 / 25",
        "SSL-VPNs, Firewalls, Core Routers, On-Prem Collaboration (SharePoint)",
        "T1190 Exploit Public-Facing App, T1505.003 Web Shell, T1055 Memory Injection",
        "Vulnerability exploitation is now #1 initial access vector (31%, DBIR 2026); 43-day median KEV patch vs. 3-day BOD 26-04 SLA.",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Perimeter appliances—specifically SSL-VPN concentrators, next-generation firewalls, SD-WAN gateways, and internet-exposed servers—have become the primary battleground of 2025–2026. Because these appliances run proprietary hardened operating systems that preclude third-party EDR agents, attackers exploit zero-days and rapidly weaponized n-days to deploy memory-resident implants, harvest Active Directory credentials, and establish covert tunnels completely invisible to host-level endpoint telemetry.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "High-impact 2025–2026 CISA KEV campaigns illustrate this velocity across major vendors: Fortinet FortiOS (CVE-2025-25249, a pre-authentication heap overflow in the cw_acd daemon deploying PivotC2); Cisco Secure Firewall Management Center (CVE-2026-20079, unauthenticated root-level auth bypass exploited by Qilin and Sandworm) and Cisco ASA/FTD flaws (CVE-2026-76418, CVE-2026-76466); Palo Alto PAN-OS GlobalProtect and management interfaces (CVE-2026-0257 auth bypass, CVE-2026-0300 Captive Portal buffer overflow, CVE-2026-0322 root RCE); Ivanti Connect Secure zero-day chains (CVE-2026-104935 / 111357 / 118527 abused by UTA0576 with memory-resident payloads evading local integrity checkers); and Microsoft SharePoint 'ToolShell' and 2026 deserialization/RCE waves (CVE-2025-49704, CVE-2025-53770, CVE-2026-50522 CVSS 9.8).", bold_prefix="Verified CVEs & Real-World Cases: ")
    add_body(doc, "Underlying weaknesses include CWE-122 (Heap-Based Buffer Overflow), CWE-287 (Improper Authentication), CWE-502 (Deserialization of Untrusted Data), and CWE-798 (Hard-coded Credentials), aggravated by exposed management interfaces and delayed patching (43-day median KEV lag). Attackers map directly to T1190, T1133 (External Remote Services), and T1078 (Valid Accounts post-harvest).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Almost Certain (5/5) because 31% of breaches originate via vulnerability exploitation while only 26% of KEVs are fully remediated. Impact is Major (4/5)—often cascading to Catastrophic when combined with ransomware—because perimeter compromise compromises internal network trust boundaries and exposes entire enterprise directories.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 3 ---
    add_h2(doc, "3.3 Threat 3 (T3): Cloud Identity Compromise, Session Hijacking & NHI Abuse", "sec3_3")
    add_threat_card(
        doc, "T3", "CRITICAL", "L=4 × I=5 = 20 / 25",
        "Entra ID / Okta, AWS/Azure/GCP IAM, SaaS APIs, Service Accounts & AI Agents",
        "T1539 Steal Web Session Cookie, T1556 Modify Auth Process, T1528 OAuth Token",
        "82% of detections malware-free (CrowdStrike 2026); ~60% of compromised accounts had MFA enabled (Obsidian).",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Rather than breaking through hardened firewalls with noisy malware, adversaries increasingly 'log in' by targeting the post-authentication identity plane across Identity Providers (IdPs such as Microsoft Entra ID and Okta) and SaaS platforms. Four sub-vectors dominate: (1) Infostealer malware (Lumma, RedLine, StealC) exfiltrating active browser session cookies and tokens from corporate endpoints (10%–15% of corporate stealer logs now expose enterprise IdP assets); (2) Adversary-in-the-Middle (AiTM) reverse-proxy phishing frameworks (EvilGinx) and Device Code Phishing capturing valid session tokens after the user completes legacy OTP/push MFA; (3) Malicious OAuth consent phishing granting persistent API access independent of user password resets; and (4) Non-Human Identity (NHI) sprawl across CI/CD secrets, service principals, Kubernetes workloads, and autonomous AI agents.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Incident response telemetry from Obsidian and Proofpoint underscores the 'MFA Paradox': roughly 60% of compromised corporate cloud accounts already had MFA enabled, yet attackers bypassed it cleanly via session cookie replay and refresh-token hijacking. Meanwhile, CrowdStrike reports 82% of 2026 detections involved malware-free activity blending seamlessly into administrative API calls.", bold_prefix="Empirical Evidence: ")
    add_body(doc, "Primary vulnerabilities include phishable MFA factors (SMS, TOTP, push), overly long session/refresh token lifetimes, absence of Continuous Access Evaluation (CAE), unconstrained third-party OAuth app consent, unrotated static API keys, and standing over-privileged NHI permissions lacking lifecycle offboarding (CWE-287, CWE-384 Session Fixation, CWE-732 Incorrect Permission Assignment).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Likely (4/5) given industrial-scale infostealer logs and commoditized AiTM kits. Impact is Catastrophic (5/5) because compromised IdP Global Admin or cloud workload roles permit instantaneous cross-SaaS data exfiltration, tenant takeover, and cloud infrastructure destruction.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 4 ---
    add_h2(doc, "3.4 Threat 4 (T4): AI-Powered Attacks, Deepfakes & Adversarial LLM Threats", "sec3_4")
    add_threat_card(
        doc, "T4", "HIGH", "L=4 × I=4 = 16 / 25",
        "Finance/Execs (BEC), Enterprise LLMs, RAG Vector Stores, Agentic Workflows",
        "MITRE ATLAS AML.T0051 Prompt Injection, AML.T0054 Jailbreak, AML.T0045 Agent Abuse",
        "+89% AI adversary surge (CrowdStrike); 25% malicious breaches AI-enabled ($6.00M avg); Shadow AI $5.39M avg (IBM 2026).",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "Generative and agentic AI has created a dual-vector risk surface. Offensively, attackers leverage autonomous AI agents (such as frameworks cited in FBI/IC3 public service warnings) to chain reconnaissance, vulnerability discovery, and exfiltration with near-zero decision dead-time, alongside real-time voice/video deepfakes powering executive Business Email Compromise (BEC)—a category driving $3.05 billion in 2025 FBI IC3 losses. Defensively, enterprises deploying internal LLMs, Retrieval-Augmented Generation (RAG) pipelines, and autonomous tool-calling agents face direct exploitation of AI application layers, as well as data leakage from employee 'Shadow AI' usage.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "IBM's 2026 report establishes that 25% of malicious breaches were AI-enabled (+56% YoY), costing an average of $6.00 million—over $1 million above baseline. Specific AI compromises proved even costlier: model inversion averaged $6.07 million, prompt injection $5.89 million, and shadow-AI incidents $5.39 million. CrowdStrike additionally observed prompt injection attacks executed in the wild against enterprise generative AI tools across more than 90 organizations to exfiltrate credentials and proprietary data.", bold_prefix="Empirical Evidence & Financial Impact: ")

    add_styled_table(
        doc,
        headers=["OWASP LLM Top 10 (2025)", "MITRE ATLAS Technique", "Observed Adversary Behavior & Vulnerability"],
        rows=[
            ["LLM01: Prompt Injection", "AML.T0051 (.000 Direct / .001 Indirect); AML.T0054", "Untrusted emails, web pages, or PDFs override system prompts in RAG/copilots to exfiltrate chat history or invoke unauthorized APIs."],
            ["LLM02: Sensitive Info Disclosure", "AML.T0024; AML.T0058", "Adversaries extract training secrets, internal business logic, or customer PII via crafted queries or unmonitored Shadow AI prompt leakage."],
            ["LLM03 / LLM04: Supply Chain & Poisoning", "AML.T0019; AML.T0020", "Tampering with fine-tuning datasets, vector embeddings, or ingesting compromised open-weight model files (e.g., pickle serialization flaws)."],
            ["LLM06: Excessive Agency", "AML.T0045 (Exploiting Agentic Workflows)", "Over-permissioned AI agents execute destructive SQL, OS, or SaaS actions without human-in-the-loop authorization."],
            ["LLM08: Vector & Embedding Weaknesses", "AML.T0043 / RAG ACL Bypass", "RAG stores fail to enforce document-level RBAC, allowing low-privileged users to retrieve confidential executive records."],
        ],
        col_widths=[1.85, 1.85, 3.24],
        caption="Table 2: OWASP Top 10 for LLM Applications (2025) Mapped to MITRE ATLAS TTPs",
        anchor="tbl2",
        font_size=8.2,
        cell_pad_v=46,
    )

    add_body(doc, "Likelihood is Likely (4/5) as both AI-assisted social engineering and enterprise LLM adoption accelerate without formal AI governance. Impact is Major (4/5) due to multi-million-dollar BEC wire fraud, IP exfiltration via RAG/Shadow AI, and high-cost AI incident remediation ($5.39M–$6.07M).", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 5 ---
    add_h2(doc, "3.5 Threat 5 (T5): Software Supply Chain & CI/CD Pipeline Poisoning", "sec3_5")
    add_threat_card(
        doc, "T5", "HIGH", "L=4 × I=4 = 16 / 25",
        "npm / PyPI / Hugging Face, GitHub Actions / GitLab CI, IDE Extensions, Vendors",
        "T1195.001/.002 Supply Chain Compromise, T1552 Unsecured Credentials",
        "77% orgs hit by supply chain incident (Docker/Omdia); >99% OSS malware on npm (Sonatype); self-propagating Shai-Hulud worms.",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "Threat actors increasingly bypass fortified enterprise perimeters by poisoning upstream software dependencies, developer tooling, and Continuous Integration/Continuous Deployment (CI/CD) pipelines. The 2025–2026 landscape transitioned from isolated typosquatting to industrialized automation: Sonatype reports over 99% of open-source malware volume targeting npm—including massive spam-flood campaigns (IndonesianFoods deploying >150,000 malicious packages in days) and autonomous self-propagating worms like Shai-Hulud, which harvest developer npm/GitHub tokens from compromised environments and automatically republish infected downstream packages.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Complementing package registry abuse, attackers compromise high-profile maintainer accounts via targeted phishing, distribute malicious VS Code extensions that execute with full developer workstation privileges to siphon environment variables and cloud keys, hijack misconfigured GitHub Actions/CI runners, and exploit AI coding workflows via 'slopsquatting' (pre-registering package names hallucinated by LLMs) or poisoned Hugging Face models. Docker/Omdia surveys show 77% of organizations experienced a software supply chain security incident, while 40% of IT/security leaders now rank AI-introduced risks as the #1 software supply chain threat.", bold_prefix="Empirical Evidence: ")
    add_body(doc, "Traditional post-download CVE scanners fail entirely here because malicious packages contain zero-day trojans executed automatically via npm preinstall/postinstall hooks using legitimate maintainer credentials (CWE-494 Download of Code Without Integrity Check, CWE-506 Embedded Malicious Code, CWE-1395 Dependency on Vulnerable Third-Party Component).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Likely (4/5) given 77% industry incident prevalence and 78% vendor blind spots. Impact is Major (4/5) because a single compromised CI/CD secret or production build artifact propagates malware across thousands of internal workloads or downstream customers simultaneously.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 6 ---
    add_h2(doc, "3.6 Threat 6 (T6): Nation-State APTs & Critical Infrastructure (OT/ICS) Disruption", "sec3_6")
    add_threat_card(
        doc, "T6", "HIGH", "L=3 × I=5 = 15 / 25",
        "Energy, Water, Telecom Backbones, Transportation, SCADA / PLC / Engineering Workstations",
        "MITRE ATT&CK for ICS (T0855 Unauthorized Command, T0886 Remote Services), LotL",
        "Volt Typhoon pre-positioning; Salt Typhoon telecom espionage; Dragos tracks VOLTZITE, KAMACITE, AZURITE, SYLVANITE.",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "State-sponsored Advanced Persistent Threats (APTs) have bifurcated into long-dwell intelligence espionage and disruptive cyber-physical pre-positioning across critical infrastructure. CISA, NSA, and FBI advisories highlight two landmark PRC-linked campaigns: Volt Typhoon, which pre-positions inside energy, water, and transportation networks for potential geopolitical disruption using Living-off-the-Land (LotL) administrative binaries and covert botnets (KV Botnet) built from End-of-Life SOHO and edge routers; and Salt Typhoon, which penetrates global telecommunications providers by modifying provider-edge (PE) and customer-edge (CE) router firmware, ACLs, and TACACS+ authentication, establishing covert GRE/IPsec tunnels to intercept lawful-intercept metadata and communications.", bold_prefix="Threat Mechanics & Geopolitical Campaigns: ")
    add_body(doc, "In industrial environments, Dragos and Claroty telemetry demonstrates adversary maturation from passive reconnaissance to active engineering process-mapping—identifying control loops, SCADA historians, and emergency shutdown triggers. Groups including VOLTZITE, KAMACITE, ELECTRUM, AZURITE, PYROXENE, and SYLVANITE routinely exploit IT/OT convergence seams—such as unmonitored cellular gateways (e.g., Sierra Wireless AirLink flaws), shared VPN credentials, and ESXi hypervisors hosting SCADA virtual machines—while industrial ransomware shows near-100% correlation with operational downtime.", bold_prefix="OT/ICS Convergence Risks: ")
    add_body(doc, "Key vulnerabilities include unmonitored EoL network hardware, flat IT-to-OT routing, lack of Network Detection and Response (NDR) on core switches/OT buses, legacy unauthenticated industrial protocols (Modbus, DNP3, OPC), and credential reuse across engineering workstations.", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Possible (3/5) for targeted enterprise/critical-sector targeting—higher for telecom, energy, manufacturing, and defense supply chains. Potential Impact is Catastrophic (5/5) due to physical safety hazards, multi-region infrastructure outages, custom wiper deployment, and prolonged geopolitical espionage.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- THREAT 7 ---
    add_h2(doc, "3.7 Threat 7 (T7): Post-Quantum 'Harvest Now, Decrypt Later' (HNDL) Risk", "sec3_7")
    add_threat_card(
        doc, "T7", "MEDIUM-HIGH", "L=3 × I=4 = 12 / 25",
        "Long-Shelf-Life Data (IP, Defense, Health, Financial), TLS/VPNs, PKI & HSMs",
        "T1040 Network Sniffing / Passive Traffic Capture + Future Shor's Algorithm Decryption",
        "Active HNDL collection occurring today; NIST finalized FIPS 203 (ML-KEM), FIPS 204 (ML-DSA), FIPS 205 (SLH-DSA).",
        HEX_AMBER, HEX_BG_AMBER
    )
    add_body(doc, "While fault-tolerant Cryptographically Relevant Quantum Computers (CRQCs) capable of running Shor's algorithm to factor RSA moduli and solve Elliptic Curve Discrete Logarithms remain under active development, the confidentiality threat is active immediately through 'Harvest Now, Decrypt Later' (HNDL) operations. Nation-state collectors intercept and archive encrypted TLS sessions, VPN tunnels, and sensitive data backups today with the explicit objective of retroactively decrypting high-value intellectual property, state secrets, pharmaceutical research, and medical/financial records once quantum hardware matures.", bold_prefix="Threat Mechanics & Shelf-Life Theorem: ")
    add_body(doc, "Consequently, cryptographic migration urgency is governed by Mosca's Inequality (X + Y > Z, where X is data confidentiality shelf-life, Y is enterprise migration time—typically 5–10 years for complex PKI/HSM ecosystems—and Z is time until CRQC emergence). To enable global transition, NIST finalized its foundational Post-Quantum Cryptography standards: FIPS 203 (ML-KEM, derived from CRYSTALS-Kyber for key encapsulation), FIPS 204 (ML-DSA, derived from CRYSTALS-Dilithium for primary digital signatures), and FIPS 205 (SLH-DSA, derived from SPHINCS+ as a stateless hash-based signature fallback).", bold_prefix="NIST PQC Standards & Migration Imperative: ")
    add_body(doc, "Vulnerabilities stem from CWE-327 (Use of a Broken or Risky Cryptographic Algorithm in long-horizon context), lack of a Cryptographic Bill of Materials (CBOM), hardcoded RSA-2048/ECDSA primitives inside legacy applications and embedded firmware, and absence of cryptographic agility in mTLS and HSM architectures.", bold_prefix="Associated Vulnerabilities & Weaknesses: ")
    add_body(doc, "Likelihood of passive HNDL capture against long-shelf-life traffic is Possible (3/5) for R&D, defense, healthcare, finance, and government-adjacent enterprises. Impact is Major (4/5) due to irreversible loss of long-term trade secrets, regulatory non-compliance, and invalidation of classical PKI trust anchors.", bold_prefix="Likelihood & Impact Assessment: ")

    # =======================================================================
    # SECTION 4: RISK ASSESSMENT METHODOLOGY & COMPARATIVE MATRIX
    # =======================================================================
    add_h1(doc, "4. Risk Assessment Methodology & Comparative Risk Matrix", "sec4", page_break=True)
    add_h2(doc, "4.1 Quantitative Risk Scoring Criteria (NIST SP 800-30)", "sec4_1")

    add_body(
        doc,
        "To prioritize finite cybersecurity engineering and capital budgets objectively, each threat (T1–T7) is evaluated using a two-dimensional "
        "5×5 Risk Matrix adapted from NIST SP 800-30 Rev. 1 (Guide for Conducting Risk Assessments) and calibrated with CISA KEV, CVSS v4.0, "
        "and Exploit Prediction Scoring System (EPSS) exposure telemetry. Composite Risk Score = Likelihood (1–5) × Impact (1–5), yielding a "
        "1–25 rating classified into four governance bands: Low (1–5, Accept/Monitor), Medium (6–11, Scheduled Mitigation), High (12–16, Priority "
        "Remediation ≤90 Days), and Critical (17–25, Executive Escalation & Immediate P0 Action ≤30 Days)."
    )

    add_styled_table(
        doc,
        headers=["Score", "Likelihood Level & Annualized Frequency", "Impact Level & Business / Financial / Operational Threshold"],
        rows=[
            ["1", "Rare (<5% annual probability): Requires bespoke zero-day capability or highly improbable preconditions.", "Negligible (<$50K loss): Localized single-user issue; zero operational downtime or regulatory exposure."],
            ["2", "Unlikely (5%–20%): Targeted opportunistic probing; mitigating perimeter or MFA controls usually block.", "Minor ($50K–$250K): Contained department slowdown <4 hours; no external PII disclosure."],
            ["3", "Possible (21%–50%): Active global campaigns in sector; moderate attacker ROI or specialized targeting.", "Moderate ($250K–$1.5M): Single business unit outage 4–24 hours; limited customer notification required."],
            ["4", "Likely (51%–80%): Widespread automated scanning, commoditized kits (AiTM/supply chain), or active KEVs.", "Major ($1.5M–$5M): Multi-system disruption 1–5 days; material IP/PII breach; regulatory investigation."],
            ["5", "Almost Certain (>80%): Dominant global vector (e.g., 31% edge exploits, 48% ransomware) with continuous targeting.", "Catastrophic (>$5M / Systemic): Enterprise-wide shutdown >5 days, critical infrastructure/safety impact, Tier-0 takeover."],
        ],
        col_widths=[0.65, 3.12, 3.17],
        caption="Table 3: NIST SP 800-30 Likelihood & Impact Scoring Criteria",
        anchor="tbl3",
        font_size=8.5,
    )

    add_callout(
        doc,
        "Risk Escalation & Governance Threshold Policy",
        "Critical risks (17–25) require mandatory CISO briefing within 48 hours and P0 engineering mobilization within 30 days. "
        "High risks (12–16) require funded mitigation milestones inside 90 days. Medium risks (6–11) enter scheduled architectural "
        "roadmaps, while Low risks (1–5) are accepted with continuous telemetry monitoring.",
        accent_hex=HEX_ORANGE,
        bg_hex=HEX_BG_AMBER,
    )

    add_h2(doc, "4.2 Consolidated Enterprise Threat Risk Register", "sec4_2", page_break=True)

    add_body(
        doc,
        "Table 4 summarizes Inherent Risk (current unmitigated enterprise exposure based on 2025–2026 baseline controls) alongside Projected "
        "Residual Risk following full 12-month execution of the Strategic Plan (Section 5). Across all seven threats, total composite risk falls "
        "from 124/175 to 39/175—a 68.5% enterprise risk reduction, eliminating every Critical and High exposure."
    )

    add_styled_table(
        doc,
        headers=["ID", "Cyber Threat Category", "Key CVEs / CWEs / TTPs", "Inh. L×I", "Inherent Score", "Res. L×I", "Residual Score", "Risk Drop"],
        rows=[
            ["T1", "Ransomware (RaaS) & Multi-Extortion", "T1486, T1490, T1567; ESXi/AD abuse", "5 × 5", "25 (Critical)", "2 × 3", "6 (Medium)", "-76%"],
            ["T2", "Zero-Day & Edge Appliance Exploit", "CVE-2025-25249, CVE-2026-20079, -0257", "5 × 4", "20 (Critical)", "2 × 3", "6 (Medium)", "-70%"],
            ["T3", "Cloud Identity, Session & NHI Abuse", "AiTM, OAuth T1528, Lumma, NHI sprawl", "4 × 5", "20 (Critical)", "2 × 3", "6 (Medium)", "-70%"],
            ["T4", "AI Attacks, Deepfakes & LLM Risks", "OWASP LLM01–08, ATLAS AML.T0051", "4 × 4", "16 (High)", "3 × 2", "6 (Medium)", "-63%"],
            ["T5", "Software Supply Chain & CI/CD", "Shai-Hulud, T1195, IDE/GitHub tokens", "4 × 4", "16 (High)", "2 × 3", "6 (Medium)", "-63%"],
            ["T6", "Nation-State APT & OT/ICS Disruption", "Volt/Salt Typhoon, VOLTZITE, LotL", "3 × 5", "15 (High)", "2 × 3", "6 (Medium)", "-60%"],
            ["T7", "Post-Quantum HNDL Cryptographic Risk", "Shor's vs RSA/ECC; FIPS 203/204/205", "3 × 4", "12 (High)", "1 × 3", "3 (Low)", "-75%"],
        ],
        col_widths=[0.42, 1.72, 1.72, 0.56, 0.85, 0.56, 0.65, 0.46],
        caption="Table 4: Consolidated Enterprise Threat Risk Register (Inherent vs. Residual Risk)",
        anchor="tbl4",
        font_size=7.9,
        cell_pad_v=34,
    )

    add_figure(
        doc,
        "fig3_threat_risk_matrix.png",
        "Figure 3: Enterprise 5×5 Inherent Risk Heatmap (Panel A) and Target Residual Risk Reduction Across Threats T1–T7 (Panel B).",
        "fig3",
        width_in=6.55,
    )

    # =======================================================================
    # SECTION 5: STRATEGIC RISK MANAGEMENT & THREAT PREVENTION PLAN
    # =======================================================================
    add_h1(doc, "5. Strategic Risk Management & Threat Prevention Plan", "sec5", page_break=True)
    add_h2(doc, "5.1 Architectural Alignment: NIST CSF 2.0 & CISA ZTMM v2.0", "sec5_1")

    add_body(
        doc,
        "To counter threats operating at 29-minute breakout speeds across fragmented cloud, developer, and edge environments, security strategy "
        "must replace reactive point tools with a unified control plane. The strategic architecture integrates the six functions of NIST CSF 2.0 "
        "(Govern, Identify, Protect, Detect, Respond, Recover) across the five pillars of CISA's Zero Trust Maturity Model (ZTMM) Version 2.0 "
        "(Identity, Devices, Networks, Applications & Workloads, and Data). Importantly, NIST CSF 2.0 elevates Govern (GV) to a cross-cutting "
        "foundation—mandating formal board risk appetite, AI usage governance, software supply chain requirements, and cryptographic transition oversight."
    )

    add_figure(
        doc,
        "fig4_nist_csf_defense_architecture.png",
        "Figure 4: Integrated Strategic Cyber Defense Architecture Mapping NIST CSF 2.0 Functions to CISA ZTMM v2.0 Pillars and Threat Mitigations.",
        "fig4",
        width_in=6.9,
    )

    add_h2(doc, "5.2 Seven Core Strategic Initiatives & Actionable Controls", "sec5_2")
    add_body(
        doc,
        "Complex high-level strategies frequently stall during implementation when not decomposed into verifiable engineering actions. Below, "
        "each of the seven strategic initiatives is broken down into specific operational steps, owners, and target threat mitigations:"
    )

    strategies = [
        (
            "Strategy S1 — Risk-Based Attack Surface & Edge Vulnerability Governance (Mitigates T2, T1, T6)",
            "Closes the 43-day median KEV patching gap and eliminates unmonitored perimeter exposure.",
            [
                ("Step 1.1 — Continuous External Attack Surface Management (EASM): ", "Deploy automated daily external discovery scanning across all public IPs, VPN concentrators, firewalls, and shadow cloud instances; isolate administrative management interfaces from the public internet behind bastion/ZTNA gateways."),
                ("Step 1.2 — KEV & EPSS SLA Prioritization: ", "Replace static CVSS-only triage with CISA KEV + EPSS (≥0.5) risk scoring. Enforce a mandatory 72-hour patch/virtual-patch SLA for internet-facing KEVs (aligned with CISA BOD 26-04) and 14 days for internal critical flaws."),
                ("Step 1.3 — End-of-Life (EoL) Hardware Eradication & Edge Forensics: ", "Maintain a zero-tolerance retirement schedule for EoL/EoS routers and SOHO gateways; whenever an edge KEV is patched, run vendor memory-integrity diagnostics and hunt for pre-patch persistence/web shells before declaring closure."),
            ]
        ),
        (
            "Strategy S2 — Phishing-Resistant Identity & Non-Human Identity (NHI) Lifecycle Control (Mitigates T3, T1)",
            "Neutralizes AiTM session hijacking, infostealer token replay, and OAuth/NHI abuse.",
            [
                ("Step 2.1 — Universal FIDO2 / WebAuthn Passkeys: ", "Eliminate phishable SMS, TOTP, and push MFA across all workforce, privileged, and VPN logins; enforce hardware-bound FIDO2 security keys or device-bound passkeys that cryptographically bind authentication to the legitimate origin domain."),
                ("Step 2.2 — Continuous Access Evaluation (CAE) & ITDR: ", "Bind IdP tokens to managed device posture (Conditional Access), shrink refresh token lifetimes for sensitive apps, and deploy Identity Threat Detection & Response (ITDR) to auto-revoke sessions upon impossible travel, anomalous IP ASN shifts, or MFA tampering."),
                ("Step 2.3 — OAuth Governance & Ephemeral NHI Secrets: ", "Disable unverified user OAuth app consent (require admin approval workflow), prune stale API grants quarterly, migrate CI/CD pipelines and service principals from static keys to short-lived OIDC/workload identity federation, and inventory all AI agent credentials."),
            ]
        ),
        (
            "Strategy S3 — Autonomous Speed Detection & 1-10-60 SOAR Containment (Mitigates T1, T2, T3, T6)",
            "Compresses detection and lateral isolation well inside the 29-minute average eCrime breakout window.",
            [
                ("Step 3.1 — Network Detection & Response (NDR) at Edge/Core: ", "Because EDR cannot run on firewalls/routers, instrument core switches, DMZs, and router span ports with NDR and NetFlow/Syslog analytics to catch unauthorized GRE/IPsec tunnels, TACACS+/ACL edits, and east-west scanning."),
                ("Step 3.2 — Behavioral LotL Threat Hunting: ", "Deploy EDR across 100% of endpoints and ESXi/Linux servers with MITRE ATT&CK behavioral rules detecting Living-off-the-Land binaries (PowerShell, WMI, certutil, living-off-trusted-cloud APIs)."),
                ("Step 3.3 — Automated 1-10-60 SOAR Playbooks: ", "Target 1-minute detection, 10-minute triage, and ≤15-minute automated host quarantine/IdP session revocation via SOAR playbooks—leveraging security AI automation shown by IBM to save ~$2.0M per breach."),
            ]
        ),
        (
            "Strategy S4 — Ransomware Cyber Resilience & Verified Recovery Engineering (Mitigates T1, T6)",
            "Guarantees business continuity without ransom payment, protecting against data encryption and wiper attacks.",
            [
                ("Step 4.1 — Immutable Air-Gapped 3-2-1-1-0 Backups: ", "Enforce 3 copies on 2 media types, 1 offsite, 1 logically air-gapped & object-lock immutable, and 0 unverified recovery tests; decouple backup console credentials from corporate Active Directory."),
                ("Step 4.2 — Tier-0 & Hypervisor Hardening: ", "Isolate Domain Controllers, PKI, and VMware vCenter/ESXi management interfaces on dedicated jump-host VLANs with MFA; disable unused SMBv1/RDP lateral pathways and enforce microsegmentation between workstation and server tiers."),
                ("Step 4.3 — Clean-Room Rebuild & Tabletop Exercises: ", "Maintain tested golden-image rebuild runbooks targeting <4-hour Recovery Time Objective (RTO) for Tier-1 systems, validated through quarterly cross-functional ransomware & extortion tabletop simulations."),
            ]
        ),
        (
            "Strategy S5 — Software Supply Chain & CI/CD Integrity Assurance (Mitigates T5)",
            "Neutralizes package worms (Shai-Hulud), malicious IDE extensions, and build pipeline poisoning.",
            [
                ("Step 5.1 — Hardened Private Registry & Install-Time Guardrails: ", "Route all npm/PyPI/container pulls through a vetted private artifact proxy with quarantine delays for newly published packages; disable automatic lifecycle script execution (--ignore-scripts) in CI and monitor runtime package behavior."),
                ("Step 5.2 — SLSA Build Provenance, SBOM & Ephemeral Runners: ", "Enforce NIST SSDF / SLSA Level 2+ cryptographic artifact signing, generate automated CycloneDX/SPDX SBOMs per release, run builds on ephemeral sandboxed runners with short-lived OIDC tokens, and require FIDO2 MFA for repository maintainers."),
                ("Step 5.3 — Developer Workstation & AI Package Verification: ", "Enforce an allowlist for IDE/VS Code extensions, deploy pre-commit secret scanning, and validate LLM-suggested dependencies against verified registry hashes to defeat slopsquatting."),
            ]
        ),
        (
            "Strategy S6 — Enterprise AI Governance, LLM Guardrails & Anti-Deepfake Controls (Mitigates T4)",
            "Eliminates Shadow AI exposure ($5.39M avg cost) and secures enterprise AI/RAG applications.",
            [
                ("Step 6.1 — Sanctioned Enterprise AI Gateway & DLP: ", "Provide an approved, privacy-preserving enterprise LLM portal while blocking unsanctioned public AI uploads at the Secure Web Gateway/CASB; apply automated PII/secret redaction guardrails."),
                ("Step 6.2 — OWASP LLM Top 10 & Agent Least Privilege: ", "Enforce strict input/output sanitization against direct/indirect prompt injection (LLM01), document-level ACL filtering in RAG vector databases (LLM08), and mandatory human-in-the-loop approval for high-impact AI agent tool calls (LLM06)."),
                ("Step 6.3 — MITRE ATLAS Red-Teaming & BEC Voice/Video Verification: ", "Integrate automated adversarial AI red-teaming (Promptfoo, Garak, PyRIT) into MLSecOps CI/CD; institute dual-channel out-of-band cryptographic/callback verification for all wire transfers and credential resets to defeat deepfake BEC."),
            ]
        ),
        (
            "Strategy S7 — IT/OT Convergence Hardening & Post-Quantum Migration (Mitigates T6, T7)",
            "Protects cyber-physical systems from state disruption and shields long-shelf-life data from HNDL.",
            [
                ("Step 7.1 — Strict Purdue-Model IT/OT Segmentation: ", "Eliminate direct internet/cellular gateway paths into OT zones (addressing VOLTZITE/AirLink vectors); enforce unidirectional gateways or hardened industrial DMZs with separate OT identity directories and passive ICS network monitoring."),
                ("Step 7.2 — Cryptographic Bill of Materials (CBOM) Discovery: ", "Inventory all TLS endpoints, PKI certificates, VPNs, HSMs, and code-signing pipelines storing or transmitting long-shelf-life data (>5-year sensitivity) vulnerable to HNDL collection."),
                ("Step 7.3 — Hybrid Post-Quantum Cryptography Deployment: ", "Deploy crypto-agile TLS 1.3 and VPN upgrades implementing hybrid key encapsulation (classical ECDH + NIST FIPS 203 ML-KEM) and pilot NIST FIPS 204 (ML-DSA) / FIPS 205 (SLH-DSA) code-signing and certificate hierarchies."),
            ]
        ),
    ]

    for title, objective, steps in strategies:
        add_h3(doc, title)
        add_body(doc, objective, bold_prefix="Strategic Objective: ", space_after=3)
        for lead, desc in steps:
            add_bullet(doc, lead, desc)

    # =======================================================================
    # SECTION 6: PHASED ROADMAP, ACTION PLAN & KPIS
    # =======================================================================
    add_h1(doc, "6. Phased Implementation Roadmap, Action Plan & Governance KPIs", "sec6", page_break=True)
    add_h2(doc, "6.1 12-Month Four-Phase Execution Matrix", "sec6_1")

    add_body(
        doc,
        "To deliver rapid risk reduction without overwhelming operational bandwidth, execution is sequenced across four horizons over 12 months. "
        "Phase 1 immediately eliminates critical perimeter, backup, and OAuth exposures within 30 days—reducing composite enterprise risk by 26% "
        "before deeper architectural zero-trust and quantum initiatives scale."
    )

    add_styled_table(
        doc,
        headers=["Phase & Horizon", "Workstream & Actionable Deliverables", "Priority", "NIST CSF 2.0", "Accountable Owner", "Exit / Success Criterion"],
        rows=[
            ["Phase 1: Immediate\n(Days 0–30)", "W1: Audit public edge devices, isolate mgmt ports, patch all CISA KEVs, decommission EoL gear.", "P0", "ID.AM / PR.PS", "SecOps & NetEng", "100% KEV edge triage; 0 exposed mgmt UIs."],
            ["Phase 1: Immediate\n(Days 0–30)", "W2: Enforce offline/immutable 3-2-1-1-0 backups decoupled from AD; run executive ransomware tabletop.", "P0", "RC.RP / GV.RM", "Infra & CISO", "1st verified clean restore test logged."],
            ["Phase 1: Immediate\n(Days 0–30)", "W3: Revoke stale OAuth apps/NHI keys; publish Shadow AI policy & deploy sanctioned LLM gateway.", "P0", "GV.OC / PR.AA", "IAM & Governance", "100% dormant OAuth pruned; AI DLP live."],
            ["Phase 2: Foundational\n(Days 31–90)", "W4: Roll out phishing-resistant FIDO2/WebAuthn MFA for admins, VPN, and remote workforce.", "P1", "PR.AA", "IAM Lead", "100% privileged & ≥95% user FIDO2."],
            ["Phase 2: Foundational\n(Days 31–90)", "W5: Deploy ITDR & Continuous Access Evaluation (CAE) across Entra ID/Okta and cloud IAM.", "P1", "DE.CM / RS.MI", "SOC & IAM", "Auto-revocation on risky sessions <5m."],
            ["Phase 2: Foundational\n(Days 31–90)", "W6: Instrument core routers/DMZs with NDR; deploy SOAR 1-10-60 host/token isolation playbooks.", "P1", "DE.AE / RS.MA", "SOC Engineering", "MTTC reduced <15 min in red-team drill."],
            ["Phase 3: Architectural\n(Months 4–6)", "W7: Enforce private package proxy, --ignore-scripts, SLSA signing, SBOM gates & ephemeral CI OIDC.", "P1", "GV.SC / PR.DS", "AppSec & DevOps", "100% Tier-1 pipelines signed & SBOM."],
            ["Phase 3: Architectural\n(Months 4–6)", "W8: Implement Zero Trust microsegmentation (ZTNA) and hardened Purdue-model IT/OT DMZ.", "P1", "PR.IR / PR.AA", "NetArch & OT", "Zero lateral SMB/RDP paths across tiers."],
            ["Phase 3: Architectural\n(Months 4–6)", "W9: Operationalize OWASP LLM guardrails, RAG RBAC, ATLAS red-teaming & BEC callback checks.", "P2", "ID.RA / PR.DS", "AI Sec & Finance", "Quarterly Promptfoo/Garak pass ≥95%."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W10: Complete enterprise Cryptographic Bill of Materials (CBOM) for long-shelf-life assets.", "P2", "ID.AM / ID.RA", "Crypto & Arch", "100% RSA/ECC crypto inventory mapped."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W11: Deploy hybrid PQC (NIST FIPS 203 ML-KEM) TLS/VPN pilot and FIPS 204 signing readiness.", "P2", "PR.DS", "Crypto & NetEng", "Hybrid PQC live on Tier-1 external APIs."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W12: Institutionalize Continuous Threat Exposure Mgmt (CTEM) & quarterly adversary emulation.", "P2", "GV.OV / DE.AE", "CISO & Threat Intel", "Residual Risk Index ≤35 (-69% drop)."],
        ],
        col_widths=[1.02, 2.15, 0.48, 0.85, 0.92, 1.52],
        caption="Table 5: Phased 12-Month Strategic Action Plan & Ownership Matrix",
        anchor="tbl5",
        font_size=8.0,
    )

    add_figure(
        doc,
        "fig5_strategic_roadmap_gantt.png",
        "Figure 5: 12-Month Phased Strategic Execution Roadmap (Panel A) and Projected Cumulative Risk Index Reduction (Panel B).",
        "fig5",
        width_in=6.9,
    )

    add_h2(doc, "6.2 Executive KRI / KPI Performance Scorecard", "sec6_2")

    add_body(
        doc,
        "Sustained threat mitigation requires continuous measurement. Table 6 establishes board-level Key Risk Indicators (KRIs) and operational "
        "Key Performance Indicators (KPIs) comparing 2026 global industry baselines against target post-transformation thresholds."
    )

    add_styled_table(
        doc,
        headers=["Metric / Governance Indicator", "2026 Industry Baseline", "12-Month Target SLA", "Measurement Cadence", "Accountable Owner"],
        rows=[
            ["Critical Edge KEV Remediation Latency", "43 days median (26% full compliance)", "≤ 72 hours (≥ 99% compliance)", "Weekly / Real-time EASM", "Vulnerability Mgmt Lead"],
            ["Mean Time to Contain (MTTC) Intrusions", "29 min avg breakout (Defender lag >hrs)", "≤ 15 minutes (Automated SOAR)", "Monthly / Purple Team", "SOC Director"],
            ["Phishing-Resistant MFA Coverage (FIDO2)", "~40% effective (60% breached w/ legacy MFA)", "100% Privileged; ≥ 98% Workforce", "Bi-weekly IdP Audit", "IAM Architect"],
            ["Non-Human Identity (NHI) Static Secret Age", "Unbounded / stale standing keys", "≤ 24 hrs (Ephemeral OIDC); 0 stale OAuth", "Continuous Secrets Scan", "Cloud / DevSecOps Lead"],
            ["Verified Immutable Backup Recovery Time", "3.87 weeks disruption (Healthcare avg)", "≤ 4 hours RTO (Tier-1); 100% clean tests", "Quarterly Clean-Room Drill", "Infrastructure Lead"],
            ["Signed CI/CD & SBOM Pipeline Coverage", "77% orgs hit by supply chain incident", "100% production builds SLSA-signed", "Every Release Gate", "AppSec / Platform Lead"],
            ["Shadow AI / Unsanctioned LLM Leakage", "$5.39M avg breach cost; low oversight", "< 1% unapproved traffic; 100% DLP block", "Monthly SWG/CASB Telemetry", "AI Governance Officer"],
            ["Composite Enterprise Risk Exposure Index", "100 (Inherent Score 124 / 175)", "≤ 31 (Residual Score 39 / 175; -68.5%)", "Quarterly Board Review", "CISO"],
        ],
        col_widths=[1.85, 1.55, 1.50, 1.04, 1.00],
        caption="Table 6: Strategic Governance KPI & KRI Target Scorecard",
        anchor="tbl6",
        font_size=8.2,
        trailing_space=False,
    )

    # =======================================================================
    # SECTION 7: CONCLUSION
    # =======================================================================
    add_h1(doc, "7. Conclusion", "sec7", page_break=True)

    add_body(
        doc,
        "The 2025–2026 cyber threat landscape demonstrates that adversaries no longer rely solely on bespoke zero-days or slow human-paced malware "
        "campaigns. Instead, threat actors exploit an expanding asymmetry: internet-facing edge vulnerabilities (now #1 in initial access at 31%), "
        "industrialized session-hijacking identity kits bypassing traditional MFA, autonomous AI speed (compressing breakout time to 29 minutes), "
        "self-propagating software supply chain worms, and persistent state-sponsored OT/ICS and telecom pre-positioning—while quietly archiving "
        "encrypted data for post-quantum decryption."
    )
    add_body(
        doc,
        "Organizations that remain anchored to legacy perimeter trust, 43-day manual patching queues, phishable OTP authentication, and siloed IT/OT "
        "or shadow-AI blind spots face existential operational disruption and record financial losses averaging $4.99 million to $11.50 million. "
        "However, empirical telemetry equally proves that disciplined defense works: enterprises adopting security automation save ~$2.0 million per "
        "incident, and systematic alignment of NIST CSF 2.0, CISA ZTMM v2.0, phishing-resistant FIDO2 authentication, 72-hour edge governance, "
        "immutable recovery engineering, and NIST PQC standards cuts aggregate enterprise risk exposure by nearly 69% within a single annual budget cycle. "
        "Executing the phased 12-month roadmap outlined in this report transforms cybersecurity from a reactive cost center into measurable operational resilience."
    )

    # =======================================================================
    # SECTION 8: REFERENCES & AUTHORITATIVE SOURCES
    # =======================================================================
    add_h1(doc, "8. References & Authoritative Sources", "sec8", page_break=False)

    refs = [
        "[1] Verizon Business. (2025 & 2026). Data Breach Investigations Report (DBIR) — Initial Access, Ransomware Prevalence & KEV Remediation Telemetry.",
        "[2] IBM Security & Ponemon Institute. (2025 & 2026). Cost of a Data Breach Report — Global & U.S. Breach Averages, AI-Enabled Attacks, Shadow AI & Automation Savings.",
        "[3] CrowdStrike. (2026). CrowdStrike Global Threat Report — eCrime Breakout Time (29 Min / 27 Sec), Malware-Free Detections (82%) & AI-Enabled Adversaries (+89%).",
        "[4] European Union Agency for Cybersecurity (ENISA). (2025–2026). ENISA Threat Landscape (ETL) — DDoS vs. Intrusion Impact, Phishing & Sector Exposure.",
        "[5] Cybersecurity and Infrastructure Security Agency (CISA). (2025–2026). Known Exploited Vulnerabilities (KEV) Catalog, Binding Operational Directive (BOD) 26-04 & End-of-Support Edge Guidance.",
        "[6] CISA, NSA & FBI Joint Cybersecurity Advisories. (2025–2026). PRC State-Sponsored Cyber Activity: Volt Typhoon (LotL / KV Botnet) and Salt Typhoon (Telecommunications Edge Infrastructure).",
        "[7] CISA. (2023/2025). Zero Trust Maturity Model (ZTMM) Version 2.0 — Five Pillars & Cross-Cutting Capabilities.",
        "[8] Federal Bureau of Investigation (FBI) Internet Crime Complaint Center (IC3). (2024 & 2025). Annual Internet Crime Reports & Public Service Announcements on AI/Agentic Threats & BEC ($3.05B 2025 Losses).",
        "[9] Sophos & Coveware (by Veeam). (2025–2026). State of Ransomware & Quarterly Ransomware Marketplace Reports — Extortion Economics, Refusal Rates & Recovery Costs.",
        "[10] Dragos & Claroty. (2025–2026). OT/ICS Cybersecurity Year in Review — VOLTZITE, KAMACITE, ELECTRUM, AZURITE, PYROXENE, SYLVANITE & IT/OT Convergence.",
        "[11] Sonatype, Docker/Omdia & SecurityScorecard. (2025–2026). State of the Software Supply Chain Reports — npm Malware Dominance, Shai-Hulud Worm & Third-Party Visibility Gaps.",
        "[12] Obsidian Security & Proofpoint. (2025–2026). Cloud Identity Threat Telemetry — Infostealers, AiTM MFA-Bypass & OAuth Consent Abuse.",
        "[13] OWASP Foundation. (2025). OWASP Top 10 for Large Language Model (LLM) Applications (LLM01:2025–LLM10:2025).",
        "[14] MITRE Corporation. (2025–2026). MITRE ATT&CK Enterprise & ICS Matrices and MITRE ATLAS (Adversarial Threat Landscape for Artificial-Intelligence Systems).",
        "[15] National Institute of Standards and Technology (NIST). (2024–2026). NIST Cybersecurity Framework (CSF) 2.0; NIST SP 800-30 Rev. 1; NIST Post-Quantum Cryptography Standards FIPS 203 (ML-KEM), FIPS 204 (ML-DSA), and FIPS 205 (SLH-DSA).",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.28)
        p.paragraph_format.first_line_indent = Inches(-0.28)
        p.paragraph_format.space_after = Pt(2.2)
        p.paragraph_format.line_spacing = 1.08
        r = p.add_run(ref)
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        r.font.color.rgb = RGB_DARK


def main():
    page_map = load_page_map()
    doc = Document()
    configure_document(doc)
    build_cover_page(doc)
    build_toc_page(doc, page_map)
    build_content(doc)
    doc.save(str(OUT_DOCX))
    print(f"Saved report to: {OUT_DOCX}")


if __name__ == "__main__":
    main()
