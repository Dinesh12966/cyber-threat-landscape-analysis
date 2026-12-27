"""
Build the formatted Cyber Threat Landscape Analysis and Strategic Planning
Report (.docx) with author attribution (Dinesh Jillala), APA 7 in-text
citations and clickable external reference URLs, corrected CISA BOD 26-04 /
BOD 26-02 analysis, eight threat profiles (including dedicated Phishing & BEC),
explicitly labeled projected risk-reduction estimates, and verified TOC page
numbers.
"""

import json
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.opc.constants import RELATIONSHIP_TYPE as RT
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


def add_external_hyperlink(paragraph, url: str, text: str = None, font_size: float = 8.6):
    """Add a clickable external web hyperlink to a Word paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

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

    col = OxmlElement("w:color")
    col.set(qn("w:val"), HEX_BLUE)
    rPr.append(col)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rPr.append(underline)

    run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text if text else url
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
    sec.top_margin = Inches(0.76)
    sec.bottom_margin = Inches(0.76)
    sec.left_margin = Inches(0.78)
    sec.right_margin = Inches(0.78)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.1)
    normal.font.color.rgb = RGB_DARK
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(5)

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
    fr1 = fp.add_run("Prepared by Dinesh Jillala  •  Cyber Security Analyst  •  Strategic Threat & Risk Plan\tPage ")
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
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.keep_with_next = True
    add_p_bottom_border(p, color=HEX_BLUE, sz=14)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(16.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    add_bookmark(p, anchor)
    return p


def add_h2(doc: Document, title: str, anchor: str, page_break=False):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.space_before = Pt(10 if not page_break else 4)
    p.paragraph_format.space_after = Pt(4.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(12.6)
    r.font.bold = True
    r.font.color.rgb = RGB_BLUE
    add_bookmark(p, anchor)
    return p


def add_h3(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7.5)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.8)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc: Document, text: str, bold_prefix: str = None, space_after: float = 4.6):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.14
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(10.0)
        rb.font.bold = True
        rb.font.color.rgb = RGB_NAVY
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.color.rgb = RGB_DARK
    return p


def add_bullet(doc: Document, lead: str, text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.13
    if lead:
        rl = p.add_run(lead)
        rl.font.name = "Calibri"
        rl.font.size = Pt(9.8)
        rl.font.bold = True
        rl.font.color.rgb = RGB_NAVY
    rt = p.add_run(text)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.8)
    rt.font.color.rgb = RGB_DARK
    return p


def add_callout(doc: Document, title: str, body: str, accent_hex=HEX_BLUE, bg_hex=HEX_BG_BLUE, pad_v: int = 85, trail_pt: float = 3.0):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.94)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=pad_v, bottom=pad_v, left=145, right=125)
    set_cell_borders(
        cell,
        left={"val": "single", "sz": 24, "color": accent_hex},
        top={"val": "single", "sz": 4, "color": HEX_BORDER},
        bottom={"val": "single", "sz": 4, "color": HEX_BORDER},
        right={"val": "single", "sz": 4, "color": HEX_BORDER},
    )
    prevent_row_split(tbl.rows[0])

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2.5)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.2)
    rt.font.bold = True
    rt.font.color.rgb = RGBColor.from_string(accent_hex)

    pb = cell.add_paragraph()
    pb.paragraph_format.space_after = Pt(0)
    pb.paragraph_format.line_spacing = 1.13
    rb = pb.add_run(body)
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.5)
    rb.font.color.rgb = RGB_DARK

    if trail_pt > 0:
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
            set_cell_margins(c, top=60, bottom=60, left=95, right=95)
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
                r.font.size = Pt(8.0)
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
                r.font.size = Pt(9.0)
                r.font.bold = (col_idx in (0, 1))
                r.font.color.rgb = RGBColor.from_string(accent_hex) if col_idx == 0 else RGB_DARK

    pt = doc.add_paragraph()
    pt.paragraph_format.space_before = Pt(3)
    pt.paragraph_format.space_after = Pt(3.5)
    rt1 = pt.add_run("Empirical Velocity & Signal: ")
    rt1.font.name = "Calibri"
    rt1.font.size = Pt(9.3)
    rt1.font.bold = True
    rt1.font.color.rgb = RGB_SLATE
    rt2 = pt.add_run(trend)
    rt2.font.name = "Calibri"
    rt2.font.size = Pt(9.3)
    rt2.font.italic = True
    rt2.font.color.rgb = RGB_SLATE


def add_styled_table(doc: Document, headers: list, rows: list, col_widths: list,
                     caption: str = None, anchor: str = None, font_size: float = 8.6,
                     cell_pad_v: int = 50, cap_before: float = 6, trailing_space: bool = True):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(cap_before)
        pc.paragraph_format.space_after = Pt(3.5)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.6)
        rc.font.bold = True
        rc.font.color.rgb = RGB_NAVY
        if anchor:
            add_bookmark(pc, anchor)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=75, bottom=75, left=85, right=85)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.08
        r = p.add_run(h_text)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        bg = HEX_BG_ALT if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_v, bottom=cell_pad_v, left=85, right=85)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.11
            text_str = str(val)
            r = p.add_run(text_str)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            upper = text_str.upper()
            if "CRITICAL" in upper and len(text_str) < 28:
                r.font.bold = True
                r.font.color.rgb = RGB_CRIMSON
            elif ("HIGH" in upper or "P0" == upper.strip()) and len(text_str) < 24:
                r.font.bold = True
                r.font.color.rgb = RGB_ORANGE
            elif "MEDIUM" in upper and len(text_str) < 28:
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
        sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_figure(doc: Document, filename: str, caption: str, anchor: str, width_in: float = 6.9):
    img_path = CHARTS_DIR / filename
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2.5)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(7)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.0)
    rc.font.bold = True
    rc.font.italic = True
    rc.font.color.rgb = RGB_SLATE
    add_bookmark(p_cap, anchor)


# ---------------------------------------------------------------------------
# Cover Page & TOC
# ---------------------------------------------------------------------------
def build_cover_page(doc: Document):
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    c = banner.cell(0, 0)
    c.width = Inches(6.94)
    set_cell_shading(c, HEX_NAVY)
    set_cell_margins(c, top=240, bottom=240, left=240, right=240)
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
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run(
        "An Empirical Assessment of Global Adversary Tactics, Edge & Identity Exploitation, Phishing/BEC, "
        "AI-Enabled Threats, Supply Chain Compromise, and a NIST CSF 2.0 / Zero Trust Strategic Roadmap"
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(11.5)
    r_sub.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    p_auth = c.add_paragraph()
    p_auth.paragraph_format.space_after = Pt(2)
    r_auth = p_auth.add_run("Author: Dinesh Jillala   |   Role: Cyber Security Analyst   |   December 27, 2026")
    r_auth.font.name = "Calibri"
    r_auth.font.size = Pt(10.5)
    r_auth.font.bold = True
    r_auth.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_after = Pt(12)

    kpi_tbl = doc.add_table(rows=2, cols=4)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpi_tbl.autofit = False
    kpi_vals = ["31%", "29 min", "$4.99M", "48%"]
    kpi_lbls = [
        "Vulnerability Exploitation\n(#1 Initial Access; Verizon, 2026)",
        "Avg. eCrime Breakout Time\n(CrowdStrike, 2026)",
        "Global Avg. Breach Cost\n(+12% YoY; IBM Security, 2026)",
        "Breaches Involving\nRansomware (Verizon, 2026)",
    ]
    kpi_cols = [HEX_CRIMSON, HEX_ORANGE, HEX_BLUE, HEX_AMBER]
    for idx in range(4):
        c0 = kpi_tbl.cell(0, idx)
        c1 = kpi_tbl.cell(1, idx)
        c0.width = Inches(1.735)
        c1.width = Inches(1.735)
        set_cell_shading(c0, HEX_BG_ALT)
        set_cell_shading(c1, HEX_BG_ALT)
        set_cell_margins(c0, top=105, bottom=20, left=80, right=80)
        set_cell_margins(c1, top=10, bottom=105, left=80, right=80)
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
        rl.font.size = Pt(8.3)
        rl.font.color.rgb = RGB_SLATE
    prevent_row_split(kpi_tbl.rows[0])
    prevent_row_split(kpi_tbl.rows[1])

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_after = Pt(14)

    add_callout(
        doc,
        "Assessment Scope & Analytical Methodology",
        "Prepared by Dinesh Jillala (Cyber Security Analyst), this report synthesizes empirical 2025–2026 threat "
        "intelligence from Verizon Business (2025, 2026), IBM Security & Ponemon Institute (2025, 2026), CrowdStrike (2026), "
        "ENISA (2025), CISA (2023, 2025, 2026a, 2026b, 2026c), FBI IC3 (2025, 2026), Sophos (2026), Coveware (2025), "
        "Dragos (2026), Claroty (2026), Sonatype (2026), Docker & Omdia (2026), SecurityScorecard (2026), Obsidian Security (2025), "
        "and OWASP Foundation (2025). Risks are evaluated under NIST SP 800-30 Rev. 1 (NIST, 2012) and paired with a projected "
        "12-month mitigation roadmap aligned with NIST CSF 2.0 (NIST, 2024a), CISA ZTMM v2.0 (CISA, 2023), and NIST PQC "
        "FIPS 203/204/205 (NIST, 2024b, 2024c, 2024d).",
        accent_hex=HEX_BLUE,
        bg_hex=HEX_BG_BLUE,
    )

    sp3 = doc.add_paragraph()
    sp3.paragraph_format.space_after = Pt(14)

    meta_rows = [
        ("Document Title", "Week 1 Deliverable: Cyber Threat Landscape Analysis and Strategic Planning Report"),
        ("Prepared By", "Dinesh Jillala — Cyber Security Analyst (Threat Intelligence & Enterprise Risk Strategy)"),
        ("Target Audience", "Chief Information Security Officer (CISO), Executive Leadership, Security Architecture & SOC Teams"),
        ("Intelligence Window", "2025 – 2026 Global Telemetry (Report Date: December 27, 2026)"),
        ("Frameworks Referenced", "NIST CSF 2.0, NIST SP 800-30 Rev. 1, CISA ZTMM v2.0, CISA BOD 26-02/26-04, MITRE ATT&CK & ATLAS, OWASP LLM Top 10 (2025), NIST FIPS 203/204/205"),
        ("Citation Standard & Version", "APA 7th Edition Citations with Clickable URLs  |  TLP:CLEAR  |  Version 2.0"),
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
        set_cell_margins(c0, top=70, bottom=70, left=100, right=100)
        set_cell_margins(c1, top=70, bottom=70, left=100, right=100)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.1)
        r0.font.bold = True
        r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v)
        r1.font.name = "Calibri"
        r1.font.size = Pt(9.1)
        r1.font.bold = (idx == 1)
        r1.font.color.rgb = RGB_BLUE if idx == 1 else RGB_DARK


def build_toc_page(doc: Document, page_map: dict):
    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.page_break_before = True
    p_hdr.paragraph_format.space_after = Pt(8)
    p_hdr.paragraph_format.keep_with_next = True
    add_p_bottom_border(p_hdr, color=HEX_BLUE, sz=14)
    r = p_hdr.add_run("Table of Contents")
    r.font.name = "Calibri"
    r.font.size = Pt(16.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    toc_entries = [
        ("1. Executive Summary", "sec1", 0),
        ("2. Introduction to the Global Cyber Threat Landscape (2025–2026)", "sec2", 0),
        ("    2.1 Macro Structural Shifts & Adversary Velocity", "sec2_1", 1),
        ("    2.2 Economic Impact & Federal Risk-Based Directives (BOD 26-04 / 26-02)", "sec2_2", 1),
        ("3. In-Depth Analysis of Eight Major Cyber Threats", "sec3", 0),
        ("    3.1 T1: Ransomware-as-a-Service (RaaS) & Multi-Extortion Campaigns", "sec3_1", 1),
        ("    3.2 T2: Zero-Day & Perimeter Edge Appliance Exploitation", "sec3_2", 1),
        ("    3.3 T3: Cloud Identity Compromise, Session Hijacking & NHI Abuse", "sec3_3", 1),
        ("    3.4 T4: Phishing, Social Engineering & Business Email Compromise (BEC)", "sec3_4", 1),
        ("    3.5 T5: AI-Powered Attacks, Deepfakes & Adversarial LLM Threats", "sec3_5", 1),
        ("    3.6 T6: Software Supply Chain & CI/CD Pipeline Poisoning", "sec3_6", 1),
        ("    3.7 T7: Nation-State APTs & Critical Infrastructure (OT/ICS) Disruption", "sec3_7", 1),
        ("    3.8 T8: Post-Quantum 'Harvest Now, Decrypt Later' (HNDL) Risk", "sec3_8", 1),
        ("4. Risk Assessment Methodology & Comparative Risk Matrix", "sec4", 0),
        ("    4.1 Quantitative Risk Scoring Criteria (NIST SP 800-30 Rev. 1)", "sec4_1", 1),
        ("    4.2 Consolidated Risk Register & Projected Reduction Estimate", "sec4_2", 1),
        ("5. Strategic Risk Management & Threat Prevention Plan", "sec5", 0),
        ("    5.1 Architectural Alignment: NIST CSF 2.0 & CISA ZTMM v2.0", "sec5_1", 1),
        ("    5.2 Seven Core Strategic Initiatives & Actionable Controls", "sec5_2", 1),
        ("6. Phased Implementation Roadmap, Action Plan & Governance KPIs", "sec6", 0),
        ("    6.1 12-Month Four-Phase Execution Matrix", "sec6_1", 1),
        ("    6.2 Executive KRI / KPI Performance Scorecard", "sec6_2", 1),
        ("7. Conclusion", "sec7", 0),
        ("8. References (APA 7th Edition)", "sec8", 0),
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
        set_cell_margins(c0, top=38 if level == 0 else 24, bottom=38 if level == 0 else 24, left=60, right=60)
        set_cell_margins(c1, top=38 if level == 0 else 24, bottom=38 if level == 0 else 24, left=40, right=60)
        if level == 0:
            set_cell_shading(c0, HEX_BG_ALT)
            set_cell_shading(c1, HEX_BG_ALT)
        set_cell_borders(c0, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        set_cell_borders(c1, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})

        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(
            p0, anchor, label,
            font_size=9.8 if level == 0 else 9.1,
            bold=(level == 0),
            color_hex=HEX_NAVY if level == 0 else HEX_DARK_SLATE,
        )

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        pg_num = str(page_map.get(anchor, "—"))
        add_internal_hyperlink(
            p1, anchor, pg_num,
            font_size=9.6 if level == 0 else 9.0,
            bold=(level == 0),
            color_hex=HEX_BLUE if level == 0 else HEX_SLATE,
        )

    # Page 3: List of Figures & Tables + Key Acronyms Reference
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
        ("Figure 3: Quantitative Cyber Risk Assessment — 5×5 Matrix & Projected Control Impact (T1–T8)", "fig3"),
        ("Figure 4: Integrated Strategic Cyber Defense Architecture (NIST CSF 2.0 & CISA ZTMM v2.0)", "fig4"),
        ("Figure 5: 12-Month Phased Strategic Execution Roadmap & Projected Risk Reduction Estimate", "fig5"),
        ("Table 1: Headline Global Cyber Risk Telemetry Summary (2025–2026)", "tbl1"),
        ("Table 2: OWASP Top 10 for LLM Applications (2025) Mapped to MITRE ATLAS TTPs", "tbl2"),
        ("Table 3: NIST SP 800-30 Rev. 1 Likelihood & Impact Scoring Criteria", "tbl3"),
        ("Table 4: Consolidated Enterprise Threat Risk Register (Inherent vs. Projected Residual Est.)", "tbl4"),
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
        set_cell_margins(c0, top=32, bottom=32, left=60, right=60)
        set_cell_margins(c1, top=32, bottom=32, left=40, right=60)
        set_cell_borders(c0, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        set_cell_borders(c1, bottom={"val": "dotted", "sz": 4, "color": HEX_BORDER})
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(p0, anchor, label, font_size=9.1, bold=False, color_hex=HEX_DARK_SLATE)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        add_internal_hyperlink(p1, anchor, str(page_map.get(anchor, "—")), font_size=9.1, bold=False, color_hex=HEX_TEAL)

    p_acr = doc.add_paragraph()
    p_acr.paragraph_format.space_before = Pt(12)
    p_acr.paragraph_format.space_after = Pt(5)
    p_acr.paragraph_format.keep_with_next = True
    add_p_bottom_border(p_acr, color=HEX_BLUE, sz=10)
    ra = p_acr.add_run("Key Acronyms & Standards Reference")
    ra.font.name = "Calibri"
    ra.font.size = Pt(12.2)
    ra.font.bold = True
    ra.font.color.rgb = RGB_NAVY

    add_styled_table(
        doc,
        headers=["Acronym", "Full Term & Context", "Acronym", "Full Term & Context"],
        rows=[
            ["AiTM", "Adversary-in-the-Middle (Session Proxy Phishing)", "DMARC / BIMI", "Domain-Based Message Authentication / Brand Indicators"],
            ["ATLAS", "MITRE Adversarial Threat Landscape for AI Systems", "KEV", "CISA Known Exploited Vulnerabilities Catalog"],
            ["BEC / VEC", "Business / Vendor Email Compromise", "LotL", "Living off the Land (Native Admin Binary Abuse)"],
            ["BOD 26-02/04", "CISA Binding Operational Directives (EOS Edge / Risk)", "ML-KEM / DSA", "NIST FIPS 203 / 204 Post-Quantum Standards"],
            ["CAE / ITDR", "Continuous Access Evaluation / Identity Threat Detection", "NHI", "Non-Human Identity (API Keys, Bots, AI Agents)"],
            ["CBOM / SBOM", "Cryptographic / Software Bill of Materials", "NDR / SOAR", "Network Detection & Response / Security Orchestration"],
            ["CRQC / HNDL", "Quantum Computer / Harvest Now, Decrypt Later", "RaaS", "Ransomware-as-a-Service (Multi-Extortion Syndicate)"],
            ["EASM / EPSS", "External Attack Surface Mgmt / Exploit Prediction Score", "SLSA / ZTMM", "Supply-Chain Levels / CISA Zero Trust Maturity Model v2"],
        ],
        col_widths=[0.92, 2.55, 0.92, 2.55],
        font_size=8.1,
        cell_pad_v=42,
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
        "For nearly two decades, stolen credentials and phishing dominated initial enterprise compromise; however, "
        "the 2026 Data Breach Investigations Report (DBIR) documents a historic reversal in which software vulnerability "
        "exploitation surged 55% year-over-year to become the #1 initial access vector at 31% of all breaches, up from 20% "
        "in 2025 (Verizon Business, 2025, 2026). Simultaneously, adversary lateral movement speed compressed past human "
        "response thresholds: CrowdStrike (2026) records an average eCrime breakout time of 29 minutes (with a fastest "
        "observed breakout of 27 seconds), driven by an 89% increase in AI-enabled adversary operations and 82% "
        "malware-free detections.",
        space_after=4.0,
    )

    add_body(
        doc,
        "Against this acceleration, enterprise remediation capacity deteriorated. Median remediation time for Known Exploited "
        "Vulnerabilities (KEVs) stretched from 32 days in 2025 to 43 days in 2026, while full KEV remediation compliance dropped "
        "from 38% to 26% (Verizon Business, 2025, 2026)—a 2,135x velocity gap relative to 29-minute attacker breakout windows. "
        "Financial impact escalated accordingly: IBM Security & Ponemon Institute (2025, 2026) report the 2026 global average "
        "breach cost reaching $4.99 million (+12% YoY; $11.50 million in the United States), while AI-enabled breaches averaged "
        "$6.00 million and Shadow AI incidents averaged $5.39 million. Furthermore, the Federal Bureau of Investigation (FBI, 2026) "
        "Internet Crime Complaint Center (IC3) recorded over 1 million 2025 complaints and approximately $20.9 billion in reported "
        "losses, including ~$3.05 billion from Business Email Compromise (BEC).",
        space_after=4.0,
    )

    add_callout(
        doc,
        "Strategic Imperative & Projected Risk-Reduction Estimate",
        "Static 43-day manual patching cadences and legacy perimeter trust are mathematically obsolete against 29-minute breakout "
        "windows, risk-prioritized CISA BOD 26-04 Tier-1/2 mandates (3-day SLAs), session-hijacking proxies, AI-augmented BEC, and "
        "self-propagating package worms. Mitigating these risks requires shifting to a NIST CSF 2.0 (National Institute of Standards "
        "and Technology [NIST], 2024a) and CISA Zero Trust Maturity Model v2.0 (Cybersecurity and Infrastructure Security Agency [CISA], "
        "2023) architecture anchored by tiered vulnerability governance, FIDO2/WebAuthn passkeys, DMARC/BEC verification, 1-10-60 SOAR/NDR "
        "containment, immutable 3-2-1-1-0 backups, SLSA/SBOM CI/CD gates, OWASP/MITRE ATLAS AI guardrails, and NIST FIPS 203/204 "
        "post-quantum readiness. Under analyst scenario modeling (NIST SP 800-30 Rev. 1), full 12-month execution yields a projected "
        "estimate of ~68.8% composite risk reduction (from 144/200 inherent to an estimated 45/200 residual score).",
        accent_hex=HEX_TEAL,
        bg_hex=HEX_BG_TEAL,
        pad_v=60,
        trail_pt=0.0,
    )

    add_styled_table(
        doc,
        headers=["Metric / Indicator", "Observed 2025–2026 Benchmark", "Authoritative Citation", "Strategic Risk Implication"],
        rows=[
            ["Vulnerability Exploitation (Initial Access)", "31% of breaches (up from 20% in 2025; +55% YoY)", "Verizon Business (2025, 2026)", "Exposed perimeter infrastructure is now the primary entry vector."],
            ["KEV Patch Latency & Compliance", "43-day median remediation; only 26% fully patched", "Verizon Business (2026); CISA (2026b)", "Violates BOD 26-04 Tier 1/2 (3-day) and Tier 3 (14-day) SLAs."],
            ["Adversary Lateral Breakout Time", "29 minutes average (27 seconds fastest)", "CrowdStrike (2026)", "Mandates automated SOAR/EDR/ITDR containment within ≤15 minutes."],
            ["Ransomware Breach Involvement", "48% of breaches; $1.7M avg recovery (excl. ransom)", "Verizon (2026); Sophos (2026)", "Operational downtime & data extortion persist despite 70–80% refusal."],
            ["Global Data Breach Financial Cost", "$4.99M global avg ($11.50M U.S.; $6.00M AI-enabled)", "IBM Security & Ponemon (2026)", "AI attacks add ~$1M penalty; AI/automation defense saves ~$2M."],
            ["Phishing & BEC Financial Loss", "~78% of social eng. incidents; ~$3.05B 2025 BEC loss", "ENISA (2025); FBI (2026)", "Requires DMARC enforcement, FIDO2 MFA & out-of-band BEC checks."],
            ["Software Supply Chain Incidents", "77% orgs hit; >99% OSS malware volume on npm", "Docker & Omdia (2026); Sonatype (2026)", "Self-propagating worms (Shai-Hulud) bypass static CVE scanners."],
        ],
        col_widths=[1.72, 1.78, 1.32, 2.12],
        caption="Table 1: Headline Global Cyber Risk Telemetry Summary (2025–2026)",
        anchor="tbl1",
        font_size=7.6,
        cell_pad_v=22,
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
        "Modern enterprise computing has dissolved the classical network perimeter into an interconnected fabric of multi-cloud "
        "workloads, SaaS integrations, SSL-VPN/edge appliances, CI/CD build pipelines, Operational Technology (OT) gateways, and "
        "generative AI copilots. While digital agility increased, external and identity attack surfaces expanded faster than security "
        "operations centers (SOCs) could monitor them. SecurityScorecard (2026) documents a pervasive 'Confidence Paradox': 90% of "
        "IT leaders express confidence in weathering a third-party outage, yet 78% admit their security programs lack visibility "
        "across more than half of their vendor ecosystem. Four converging macro-trends define 2025–2026:"
    )
    add_bullet(doc, "1. Edge & Perimeter Weaponization: ",
               "Internet-facing firewalls, VPN gateways, and collaboration servers run with elevated privileges and lack native Endpoint "
               "Detection and Response (EDR) agents, making zero-day and rapid n-day exploits the #1 breach gateway at 31% (Verizon Business, 2026).")
    add_bullet(doc, "2. Post-Authentication Identity & Session Warfare: ",
               "With 82% of adversary detections occurring malware-free (CrowdStrike, 2026) and ~60% of breached corporate cloud accounts "
               "having standard MFA enabled (Obsidian Security, 2025), attackers hijack session cookies via infostealers, Adversary-in-the-Middle "
               "(AiTM) proxies, OAuth consent abuse, and unmanaged Non-Human Identities (NHIs).")
    add_bullet(doc, "3. Generative & Agentic AI Acceleration: ",
               "AI-enabled adversary operations surged 89% (CrowdStrike, 2026), powering hyper-personalized phishing (>80% AI-assisted per "
               "European Union Agency for Cybersecurity [ENISA], 2025), deepfake BEC, and autonomous exploitation, while unmonitored employee "
               "'Shadow AI' breaches cost an average of $5.39 million (IBM Security & Ponemon Institute, 2026).")
    add_bullet(doc, "4. Geopolitical Pre-Positioning & Quantum Readiness: ",
               "PRC-linked state actors (Volt Typhoon and Salt Typhoon) embed persistently inside critical infrastructure and telecom "
               "backbones using Living-off-the-Land (LotL) binaries and End-of-Support (EOS) routers (CISA, 2025), while harvesting encrypted "
               "traffic for future post-quantum decryption (NIST, 2024b, 2024c, 2024d).")

    add_figure(
        doc,
        "fig1_initial_access_trends.png",
        "Figure 1: Shift in Breach Initial Access Vectors (Verizon, 2025, 2026) and Velocity Gap vs. CISA BOD 26-04 Tier 1/2 SLAs (CrowdStrike, 2026; CISA, 2026b).",
        "fig1",
        width_in=6.9,
    )

    add_h2(doc, "2.2 Economic Impact & Federal Risk-Based Directives (BOD 26-04 / 26-02)", "sec2_2")

    add_body(
        doc,
        "According to ENISA (2025), Distributed Denial of Service (DDoS) campaigns—largely executed by hacktivist groups such as "
        "NoName057(16) against public administration and transport—represent over 51% of analyzed incident volume with predominantly "
        "low operational impact. Conversely, unauthorized intrusions (~40% of incidents) generate the vast majority of severe disruption "
        "via ransomware and supply chain compromise, with software vulnerability exploitation (>60%) and misconfigurations (~21%) driving "
        "known intrusion entry points (ENISA, 2025). Economically, IBM Security & Ponemon Institute (2026) record global average breach "
        "costs climbing 12% YoY to $4.99 million ($11.50 million U.S.; $6.00 million for AI-enabled breaches), whereas extensive security "
        "AI and automation saved organizations roughly $2.0 million per breach."
    )

    add_body(
        doc,
        "In response to escalating exploitation speed and the 43-day enterprise patch lag (Verizon Business, 2026), CISA overhauled "
        "federal vulnerability mandates through two complementary directives. First, Binding Operational Directive (BOD) 26-04 "
        "(Prioritizing Security Updates Based on Risk), issued June 10, 2026, consolidated and superseded BOD 22-01 and BOD 19-02 "
        "(CISA, 2026b). Rather than relying on static CVSS scores alone, BOD 26-04 evaluates each vulnerability instance across four "
        "risk variables—(1) Asset Exposure, (2) KEV Catalog Status, (3) Exploit Automation, and (4) Technical Impact (partial vs. total "
        "control)—assigning five tiered SLAs: Tier 1 (3 days plus formal forensic triage for prior compromise), Tier 2 (3 days), Tier 3 "
        "(14 days for standard KEVs), Tier 4 (60 days), and Tier 5 (fix on next upgrade) (CISA, 2026b). Second, CISA BOD 26-02 "
        "(Mitigating Risk From End-of-Support Edge Devices), issued February 5, 2026, addresses unsupported perimeter hardware that can "
        "no longer receive patches under BOD 26-04—requiring Federal Civilian Executive Branch (FCEB) agencies to migrate supported "
        "devices off EOS software immediately, complete EOS edge inventories within 3 months (May 5, 2026), and physically remove or "
        "replace legacy EOS edge devices within 18 months (August 5, 2027) (CISA, 2026a)."
    )

    add_figure(
        doc,
        "fig2_breach_economics.png",
        "Figure 2: Global Data Breach Cost Escalation by AI Attack Vector (IBM Security & Ponemon, 2025, 2026) and Enterprise Control-Gap Benchmarks.",
        "fig2",
        width_in=6.9,
    )

    # =======================================================================
    # SECTION 3: DETAILED ANALYSIS OF EIGHT MAJOR CYBER THREATS
    # =======================================================================
    add_h1(doc, "3. In-Depth Analysis of Eight Major Cyber Threats", "sec3", page_break=True)

    add_body(
        doc,
        "Eight major cyber threats impacting global organizations across IT, cloud, human/email, developer, AI, and OT/ICS "
        "environments are analyzed below (expanding beyond the five-threat baseline to separate Phishing/BEC from technical cloud "
        "identity exploitation). Each profile documents adversary mechanics, empirical metrics, CVEs/CWEs, MITRE ATT&CK / ATLAS "
        "mappings (MITRE Corporation, 2025a, 2025b), and NIST SP 800-30 inherent Likelihood and Impact ratings (NIST, 2012)."
    )

    # --- T1 ---
    add_h2(doc, "3.1 Threat 1 (T1): Ransomware-as-a-Service (RaaS) & Multi-Extortion Campaigns", "sec3_1")
    add_threat_card(
        doc, "T1", "CRITICAL", "L=5 × I=5 = 25 / 25",
        "AD Tier-0, ESXi Hypervisors, File Shares, Backups, Healthcare/Mfg",
        "TA0001 Initial Access, TA0008 Lateral Movement, TA0040 Impact (T1486, T1490)",
        "48% of all breaches (Verizon, 2026); $1.7M avg recovery cost & 70–80% refusal driving pure data extortion (Sophos, 2026; Coveware, 2025).",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Operated under an industrialized Ransomware-as-a-Service (RaaS) affiliate model—leasing encryption payloads and extortion portals to Initial Access Brokers (IABs) and crews such as Qilin, Inc/Tarnished Scorpius, and Akira—modern campaigns execute multi-extortion: encrypting servers and VMware ESXi hypervisors, exfiltrating sensitive IP/PII, destroying backups, and pressuring executives or regulators (Sophos, 2026; Coveware, 2025).", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Verizon Business (2026) identifies ransomware in 48% of confirmed breaches (up from 44% in 2025). Sophos (2026) reports 56% of attacks still encrypt corporate data, pushing average non-ransom recovery costs to $1.70 million (+11% YoY) and imposing 3.87 weeks of healthcare disruption. Because 70%–80% of victims now refuse payment (driving Sophos median payments toward $769,000 and Coveware medians near $400,000), syndicates increasingly pivot to 'pure data-theft extortion' without encryption (Coveware, 2025; Sophos, 2026).", bold_prefix="Empirical Impact & Economics: ")
    add_body(doc, "RaaS affiliates exploit unpatched edge VPN/firewall CVEs, compromised credentials (identity/credential flaws feature across up to 79% of root causes per Sophos, 2026), flat internal VLANs allowing rapid SMB/RDP pivoting, exposed hypervisor consoles, and AD-coupled backups (MITRE ATT&CK T1486, T1490, T1567; MITRE Corporation, 2025b).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Almost Certain (5/5) given automated IAB access brokering and 48% breach prevalence (Verizon Business, 2026). Impact is Catastrophic (5/5) due to multi-week downtime, Tier-0 AD compromise, and regulatory exposure.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T2 ---
    add_h2(doc, "3.2 Threat 2 (T2): Zero-Day & Perimeter Edge Appliance Exploitation", "sec3_2")
    add_threat_card(
        doc, "T2", "CRITICAL", "L=5 × I=4 = 20 / 25",
        "SSL-VPNs, Firewalls, Core Routers, On-Prem Collaboration (SharePoint)",
        "T1190 Exploit Public-Facing App, T1505.003 Web Shell, T1055 Memory Injection",
        "Vulnerability exploitation #1 initial access (31%; Verizon, 2026); 43-day median KEV lag vs. BOD 26-04 Tier 1/2 3-day SLA (CISA, 2026b).",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Perimeter appliances—SSL-VPN concentrators, firewalls, SD-WAN gateways, and internet-facing servers—have become the #1 initial access vector globally (Verizon Business, 2026). Because proprietary appliance operating systems preclude standard EDR agents, adversaries weaponize zero-days and rapid n-days to run memory-resident implants, harvest AD credentials, and tunnel laterally unseen (CISA, 2026a, 2026b, 2026c).", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Recent CISA KEV additions illustrate cross-vendor severity (CISA, 2026c): Fortinet FortiOS (CVE-2025-25249, pre-auth cw_acd heap overflow deploying PivotC2); Cisco Secure Firewall Management Center (CVE-2026-20079, unauthenticated root auth bypass exploited by Qilin and Sandworm) and ASA/FTD flaws (CVE-2026-76418, CVE-2026-76466); Palo Alto PAN-OS GlobalProtect and management flaws (CVE-2026-0257, CVE-2026-0300, CVE-2026-0322); Ivanti Connect Secure memory-resident zero-day chains abused by UTA0576 (CVE-2026-104935 / 111357 / 118527); and Microsoft SharePoint 'ToolShell' and 2026 deserialization/RCE flaws (CVE-2025-49704, CVE-2025-53770, CVE-2026-50522 CVSS 9.8).", bold_prefix="Verified CVEs & Real-World Cases: ")
    add_body(doc, "Dominant weaknesses include CWE-122 (Heap Buffer Overflow), CWE-287 (Improper Authentication), CWE-502 (Untrusted Deserialization), and CWE-798 (Hard-coded Credentials), compounded by EOS hardware that cannot receive patches under BOD 26-02 (CISA, 2026a) and slow patching (43-day median KEV lag vs. 26% full compliance; Verizon Business, 2026).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Almost Certain (5/5) given 31% breach initiation via exploits. Impact is Major (4/5)—escalating to Catastrophic when chained with ransomware—because edge compromise breaches network trust boundaries.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T3 ---
    add_h2(doc, "3.3 Threat 3 (T3): Cloud Identity Compromise, Session Hijacking & NHI Abuse", "sec3_3")
    add_threat_card(
        doc, "T3", "CRITICAL", "L=4 × I=5 = 20 / 25",
        "Entra ID / Okta, AWS/Azure/GCP IAM, SaaS APIs, Service Accounts & AI Agents",
        "T1539 Steal Web Session Cookie, T1556 Modify Auth Process, T1528 OAuth Token",
        "82% detections malware-free (CrowdStrike, 2026); ~60% of breached accounts had MFA enabled (Obsidian Security, 2025).",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "Adversaries bypass perimeter firewalls by 'logging in' through compromised cloud identities across Identity Providers (IdPs such as Microsoft Entra ID and Okta) and SaaS APIs (CrowdStrike, 2026; Obsidian Security, 2025). Four technical vectors dominate: (1) Infostealer malware (Lumma, RedLine, StealC) harvesting live browser session cookies and IdP tokens (10%–15% of corporate stealer logs expose enterprise IdP assets); (2) AiTM reverse-proxy kits (EvilGinx) and Device Code Phishing capturing post-MFA session tokens; (3) OAuth consent abuse and refresh-token hijacking retaining API persistence independent of password resets; and (4) Non-Human Identity (NHI) sprawl across CI/CD secrets, Kubernetes workloads, and autonomous AI agents.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Obsidian Security (2025) highlights the 'MFA Paradox': roughly 60% of compromised corporate cloud accounts had legacy MFA enabled, yet attackers bypassed authentication by replaying stolen session cookies and OAuth refresh tokens. CrowdStrike (2026) corroborates that 82% of all detections were malware-free, leveraging valid account abuse.", bold_prefix="Empirical Evidence: ")
    add_body(doc, "Root weaknesses include phishable MFA (SMS, TOTP, push), excessive session/refresh token lifetimes, missing Continuous Access Evaluation (CAE), unconstrained third-party OAuth consent, and unrotated static NHI credentials (CWE-287, CWE-384, CWE-732; MITRE ATT&CK T1539, T1528, T1078).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Likely (4/5) due to commercial infostealer logs and AiTM tooling. Impact is Catastrophic (5/5) because IdP Global Admin or cloud workload compromise permits rapid multi-tenant data exfiltration.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T4 (NEW DEDICATED PHISHING & BEC PROFILE) ---
    add_h2(doc, "3.4 Threat 4 (T4): Phishing, Social Engineering & Business Email Compromise (BEC)", "sec3_4")
    add_threat_card(
        doc, "T4", "CRITICAL", "L=5 × I=4 = 20 / 25",
        "Finance, Payroll, Procurement, Executives, Vendor Payment Loops, Mobile Users",
        "T1566 Phishing (.001/.002/.003), T1598 Phishing for Info, T1656 Impersonation",
        "Human element in 60–62% of breaches (Verizon, 2025); ~78% of social eng. is phishing (ENISA, 2025); ~$3.05B BEC losses (FBI, 2026).",
        HEX_CRIMSON, HEX_BG_RED
    )
    add_body(doc, "While technical identity infrastructure attacks (T3) exploit tokens and APIs, human-layer deception via Phishing and Business Email Compromise (BEC) remains the highest-volume vector targeting organizational workflows and financial disbursements. Attackers blend multi-channel spear-phishing—email lures, SMS smishing, voice vishing, QR-code 'quishing,' and HTML smuggling—with targeted Vendor Email Compromise (VEC) and executive impersonation to manipulate wire transfers, payroll routing, and gift/invoice settlements without ever deploying malware (ENISA, 2025; FBI, 2026; Verizon Business, 2025).", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Empirical data confirms relentless scale and direct monetary impact. Verizon's DBIR attributes 60%–62% of global breaches to the human element (Verizon Business, 2025), while ENISA (2025) reports phishing accounts for 77.8%–78% of all observed social-engineering incidents, with over 80% of modern campaigns utilizing generative AI to eliminate linguistic flaws and hyper-personalize lures. Financial losses are staggering: the FBI (2025, 2026) documented $2.77 billion in 2024 BEC losses across 21,442 complaints, climbing to ~$3.05 billion in 2025 reported BEC losses—consistently ranking among the highest loss-per-complaint cybercrimes.", bold_prefix="Empirical Evidence & Financial Impact: ")
    add_body(doc, "Primary exposures stem from weak email authentication (missing DMARC p=reject, DKIM, and SPF enforcement), lookalike typosquatted domains, over-trusted inbox forwarding rules, unverified vendor bank-change workflows lacking out-of-band confirmation, and mobile channel blind spots outside corporate email gateways (CWE-290 Authentication Bypass by Spoofing, CWE-345 Insufficient Verification of Data Authenticity; MITRE ATT&CK T1566, T1598, T1656).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Almost Certain (5/5) because automated AI-personalized phishing and smishing target employees continuously every day. Impact is Major (4/5)—reaching multi-million-dollar wire losses per BEC incident and serving as the primary precursor to credential/AiTM compromise.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T5 ---
    add_h2(doc, "3.5 Threat 5 (T5): AI-Powered Attacks, Deepfakes & Adversarial LLM Threats", "sec3_5")
    add_threat_card(
        doc, "T5", "HIGH", "L=4 × I=4 = 16 / 25",
        "Enterprise LLMs, RAG Vector Stores, Agentic Workflows, Shadow AI Endpoints",
        "MITRE ATLAS AML.T0051 Prompt Injection, AML.T0054 Jailbreak, AML.T0045 Agent Abuse",
        "+89% AI adversary surge (CrowdStrike, 2026); 25% malicious breaches AI-enabled ($6.00M avg); Shadow AI $5.39M (IBM Security, 2026).",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "Generative and agentic AI introduces risks distinct from standard email phishing: offensively, autonomous agentic attack frameworks (flagged by FBI IC3 advisories) chain reconnaissance and exfiltration with near-zero human latency, alongside real-time voice/video deepfakes impersonating executives on live calls (FBI, 2026). Internally, enterprises deploying LLMs, Retrieval-Augmented Generation (RAG), and tool-calling agents face adversarial exploitation of AI stacks plus corporate IP leakage via unsanctioned 'Shadow AI' (IBM Security & Ponemon Institute, 2026).", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "IBM Security & Ponemon Institute (2026) report that 25% of malicious 2026 breaches were AI-enabled (+56% YoY), averaging $6.00 million—roughly $1 million above the global baseline—with model inversion averaging $6.07 million, prompt injection $5.89 million, and shadow AI $5.39 million. CrowdStrike (2026) further observed prompt injection attacks against enterprise generative AI tools across over 90 organizations.", bold_prefix="Empirical Evidence & Financial Impact: ")

    add_styled_table(
        doc,
        headers=["OWASP LLM Top 10 (OWASP, 2025)", "MITRE ATLAS Technique (MITRE, 2025a)", "Observed Adversary Behavior & Vulnerability"],
        rows=[
            ["LLM01: Prompt Injection", "AML.T0051 (.000 Direct / .001 Indirect); AML.T0054", "Untrusted emails, web pages, or PDFs override system prompts in RAG/copilots to exfiltrate data or invoke unauthorized APIs."],
            ["LLM02: Sensitive Info Disclosure", "AML.T0024; AML.T0058", "Adversaries extract training secrets, internal logic, or PII via crafted queries or unmonitored Shadow AI leakage."],
            ["LLM03 / LLM04: Supply Chain & Poisoning", "AML.T0019; AML.T0020", "Tampering with fine-tuning datasets, vector embeddings, or ingesting compromised open-weight models (pickle flaws)."],
            ["LLM06: Excessive Agency", "AML.T0045 (Exploiting Agentic Workflows)", "Over-permissioned AI agents execute destructive SQL, OS, or SaaS tool calls without human-in-the-loop gates."],
            ["LLM08: Vector & Embedding Weaknesses", "AML.T0043 / RAG ACL Bypass", "RAG stores fail to enforce document-level RBAC, exposing confidential records to low-privileged users."],
        ],
        col_widths=[1.85, 1.85, 3.24],
        caption="Table 2: OWASP Top 10 for LLM Applications (2025) Mapped to MITRE ATLAS TTPs",
        anchor="tbl2",
        font_size=8.1,
        cell_pad_v=42,
    )

    add_body(doc, "Likelihood is Likely (4/5) as autonomous AI adoption outpaces governance. Impact is Major (4/5) given $5.39M–$6.07M average AI breach costs and systemic RAG/agent data exposure (IBM Security & Ponemon Institute, 2026).", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T6 ---
    add_h2(doc, "3.6 Threat 6 (T6): Software Supply Chain & CI/CD Pipeline Poisoning", "sec3_6")
    add_threat_card(
        doc, "T6", "HIGH", "L=4 × I=4 = 16 / 25",
        "npm / PyPI / Hugging Face, GitHub Actions / GitLab CI, IDE Extensions, Vendors",
        "T1195.001/.002 Supply Chain Compromise, T1552 Unsecured Credentials",
        "77% orgs hit by supply chain incident (Docker & Omdia, 2026); >99% OSS malware on npm (Sonatype, 2026); Shai-Hulud worms.",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "Adversaries bypass corporate perimeters by poisoning upstream open-source registries, developer tooling, and CI/CD pipelines. Sonatype (2026) reports over 99% of open-source malware volume targeting npm—driven by automated package floods (IndonesianFoods deploying >150,000 malicious packages) and self-propagating worms like Shai-Hulud, which steal developer npm/GitHub tokens and autonomously republish infected packages. Attackers also distribute malicious VS Code extensions, hijack misconfigured GitHub Actions runners, and abuse AI coding tools via 'slopsquatting' (pre-registering LLM-hallucinated package names) and poisoned Hugging Face models.", bold_prefix="Threat Mechanics & Trends: ")
    add_body(doc, "Docker & Omdia (2026) found 77% of organizations experienced a software supply chain security incident over the prior year, while 40% of IT/security leaders ranked AI-introduced risks as their #1 supply chain concern; concurrently, 78% lack visibility across >50% of their vendor ecosystem (SecurityScorecard, 2026).", bold_prefix="Empirical Evidence: ")
    add_body(doc, "Static post-download CVE scanners miss zero-day malware executed at install time via npm preinstall/postinstall hooks using legitimate stolen maintainer credentials (CWE-494, CWE-506, CWE-1395; MITRE ATT&CK T1195).", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Likely (4/5) given 77% incident prevalence (Docker & Omdia, 2026). Impact is Major (4/5) because poisoned CI/CD secrets or build artifacts propagate across production workloads and customers.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T7 ---
    add_h2(doc, "3.7 Threat 7 (T7): Nation-State APTs & Critical Infrastructure (OT/ICS) Disruption", "sec3_7")
    add_threat_card(
        doc, "T7", "HIGH", "L=3 × I=5 = 15 / 25",
        "Energy, Water, Telecom Backbones, Transportation, SCADA / PLC / Engineering Hosts",
        "MITRE ATT&CK for ICS (T0855 Unauthorized Command, T0886 Remote Services), LotL",
        "Volt Typhoon & Salt Typhoon advisories (CISA, 2025); Dragos (2026) tracks VOLTZITE, KAMACITE, AZURITE, SYLVANITE.",
        HEX_ORANGE, HEX_BG_AMBER
    )
    add_body(doc, "State-sponsored Advanced Persistent Threats (APTs) execute long-dwell espionage and cyber-physical pre-positioning. Joint advisories (CISA, 2025) detail two major PRC-linked campaigns: Volt Typhoon, pre-positioning inside energy, water, and transportation networks using Living-off-the-Land (LotL) binaries and covert KV Botnet routers; and Salt Typhoon, penetrating global telecommunications providers by modifying PE/CE router firmware, ACLs, and TACACS+ authentication to establish covert GRE/IPsec espionage tunnels.", bold_prefix="Threat Mechanics & Geopolitical Campaigns: ")
    add_body(doc, "In Operational Technology (OT) and Industrial Control Systems (ICS), Dragos (2026) and Claroty (2026) document adversaries—including VOLTZITE, KAMACITE, ELECTRUM, AZURITE, PYROXENE, and SYLVANITE—mapping control loops and emergency shutdown triggers by exploiting IT/OT seams such as cellular gateways (e.g., Sierra Wireless AirLink) and ESXi SCADA hypervisors. Industrial ransomware shows near-100% correlation with operational downtime (Dragos, 2026).", bold_prefix="OT/ICS Convergence Risks: ")
    add_body(doc, "Vulnerabilities include EOS perimeter/SOHO routers targeted under BOD 26-02 (CISA, 2026a), flat IT-to-OT routing, lack of Network Detection and Response (NDR) on core switches/OT buses, and unauthenticated Modbus/DNP3 protocols.", bold_prefix="Associated Vulnerabilities & TTPs: ")
    add_body(doc, "Likelihood is Possible (3/5) across general enterprises—elevated for telecom, energy, manufacturing, and defense supply chains. Impact is Catastrophic (5/5) due to physical safety hazards, wipers, and multi-region outages.", bold_prefix="Likelihood & Impact Assessment: ")

    # --- T8 ---
    add_h2(doc, "3.8 Threat 8 (T8): Post-Quantum 'Harvest Now, Decrypt Later' (HNDL) Risk", "sec3_8")
    add_threat_card(
        doc, "T8", "MEDIUM-HIGH", "L=3 × I=4 = 12 / 25",
        "Long-Shelf-Life Data (IP, Defense, Health, Finance), TLS/VPNs, PKI & HSMs",
        "T1040 Network Sniffing / Passive Traffic Capture + Future Shor's Algorithm Decryption",
        "Active HNDL collection occurring today; NIST finalized FIPS 203 (ML-KEM), FIPS 204 (ML-DSA), FIPS 205 (SLH-DSA) (NIST, 2024b–d).",
        HEX_AMBER, HEX_BG_AMBER
    )
    add_body(doc, "Although fault-tolerant Cryptographically Relevant Quantum Computers (CRQCs) capable of running Shor's algorithm against RSA and Elliptic Curve Cryptography (ECC) are still maturing, the confidentiality threat is active immediately through 'Harvest Now, Decrypt Later' (HNDL) collection—where nation-state interceptors archive encrypted TLS/VPN traffic today for future decryption.", bold_prefix="Threat Mechanics & Shelf-Life Theorem: ")
    add_body(doc, "Under Mosca's Inequality (X + Y > Z, comparing data confidentiality shelf-life X plus 5–10-year migration time Y against CRQC arrival Z), organizations handling long-lived IP, defense, health, or financial records must begin migration immediately. NIST finalized three foundational Post-Quantum Cryptography standards: FIPS 203 (ML-KEM, key encapsulation), FIPS 204 (ML-DSA, primary digital signatures), and FIPS 205 (SLH-DSA, stateless hash-based signature fallback) (NIST, 2024b, 2024c, 2024d).", bold_prefix="NIST PQC Standards & Migration Imperative: ")
    add_body(doc, "Weaknesses include CWE-327 (Risky Cryptographic Algorithm in long-horizon context), lack of a Cryptographic Bill of Materials (CBOM), hardcoded RSA-2048/ECDSA in legacy firmware, and lack of mTLS/HSM crypto-agility.", bold_prefix="Associated Vulnerabilities & Weaknesses: ")
    add_body(doc, "Likelihood of passive HNDL collection against sensitive traffic is Possible (3/5). Impact is Major (4/5) due to irreversible exposure of long-shelf-life secrets and classical PKI invalidation.", bold_prefix="Likelihood & Impact Assessment: ")

    # =======================================================================
    # SECTION 4: RISK ASSESSMENT METHODOLOGY & COMPARATIVE MATRIX
    # =======================================================================
    add_h1(doc, "4. Risk Assessment Methodology & Comparative Risk Matrix", "sec4", page_break=True)
    add_h2(doc, "4.1 Quantitative Risk Scoring Criteria (NIST SP 800-30 Rev. 1)", "sec4_1")

    add_body(
        doc,
        "To prioritize security investments objectively, all eight threats (T1–T8) are scored using a 5×5 Risk Matrix adapted from "
        "NIST SP 800-30 Rev. 1 (NIST, 2012) and calibrated with CISA KEV exposure (CISA, 2026c) and BOD 26-04 risk factors "
        "(CISA, 2026b). Composite Risk Score = Likelihood (1–5) × Impact (1–5), yielding a 1–25 rating across four bands: Low (1–5, "
        "Accept/Monitor), Medium (6–11, Scheduled Mitigation), High (12–16, Priority Remediation ≤90 Days), and Critical (17–25, "
        "Executive Escalation & Immediate P0 Action ≤30 Days)."
    )

    add_styled_table(
        doc,
        headers=["Score", "Likelihood Level & Annualized Frequency", "Impact Level & Business / Financial / Operational Threshold"],
        rows=[
            ["1", "Rare (<5% annual probability): Requires bespoke zero-day capability or improbable preconditions.", "Negligible (<$50K loss): Localized single-user event; zero operational downtime or regulatory impact."],
            ["2", "Unlikely (5%–20%): Targeted opportunistic probing; perimeter, DMARC, or MFA controls usually block.", "Minor ($50K–$250K): Contained department slowdown <4 hours; no external PII disclosure."],
            ["3", "Possible (21%–50%): Active sector campaigns; specialized targeting or moderate attacker ROI.", "Moderate ($250K–$1.5M): Single business unit outage 4–24 hours; limited customer notification."],
            ["4", "Likely (51%–80%): Widespread automated scanning, commoditized AiTM/supply-chain kits, or active KEVs.", "Major ($1.5M–$5M): Multi-system disruption 1–5 days; material IP/PII breach or BEC wire loss."],
            ["5", "Almost Certain (>80%): Dominant global vector (31% edge exploits, 48% ransomware, daily phishing).", "Catastrophic (>$5M / Systemic): Enterprise shutdown >5 days, critical infrastructure/safety impact, Tier-0 loss."],
        ],
        col_widths=[0.65, 3.12, 3.17],
        caption="Table 3: NIST SP 800-30 Rev. 1 Likelihood & Impact Scoring Criteria (Adapted from NIST, 2012)",
        anchor="tbl3",
        font_size=8.4,
    )

    add_callout(
        doc,
        "Risk Escalation & Governance Threshold Policy",
        "Critical inherent risks (17–25) mandate CISO executive briefing within 48 hours and P0 engineering mobilization inside 30 days. "
        "High risks (12–16) require funded remediation within 90 days. Medium risks (6–11) enter architectural roadmaps, while Low risks "
        "(1–5) are accepted with continuous monitoring (NIST, 2012, 2024a).",
        accent_hex=HEX_ORANGE,
        bg_hex=HEX_BG_AMBER,
    )

    add_h2(doc, "4.2 Consolidated Risk Register & Projected Reduction Estimate", "sec4_2", page_break=True)

    add_body(
        doc,
        "Table 4 compares Inherent Risk (unmitigated 2025–2026 baseline exposure) against a Projected Residual Risk Estimate following "
        "full 12-month implementation of Section 5 controls. Note on Estimation Methodology: Residual scores and the resulting 68.8% "
        "composite reduction (144/200 inherent to an estimated 45/200 residual) are projected analyst scenario estimates derived under "
        "NIST SP 800-30 assumptions (full SLA compliance across FIDO2, BOD 26-04/26-02, DMARC, SOAR, and immutable recovery) rather than "
        "empirically measured post-deployment telemetry."
    )

    add_styled_table(
        doc,
        headers=["ID", "Cyber Threat Category", "Key CVEs / CWEs / TTPs", "Inh. L×I", "Inherent Score", "Est. Res. L×I", "Projected Residual (Est.)", "Proj. Drop (Est.)"],
        rows=[
            ["T1", "Ransomware (RaaS) & Multi-Extortion", "T1486, T1490, T1567; ESXi/AD abuse", "5 × 5", "25 (Critical)", "2 × 3", "6 (Medium Est.)", "-76% est."],
            ["T2", "Zero-Day & Edge Appliance Exploit", "CVE-2025-25249, -20079, -0257", "5 × 4", "20 (Critical)", "2 × 3", "6 (Medium Est.)", "-70% est."],
            ["T3", "Cloud Identity, Session & NHI Abuse", "AiTM, OAuth T1528, Lumma, NHI", "4 × 5", "20 (Critical)", "2 × 3", "6 (Medium Est.)", "-70% est."],
            ["T4", "Phishing, Social Eng. & BEC Fraud", "T1566, T1656; DMARC/wire gaps", "5 × 4", "20 (Critical)", "2 × 3", "6 (Medium Est.)", "-70% est."],
            ["T5", "AI Attacks, Deepfakes & LLM Risks", "OWASP LLM01–08; AML.T0051", "4 × 4", "16 (High)", "3 × 2", "6 (Medium Est.)", "-63% est."],
            ["T6", "Software Supply Chain & CI/CD", "Shai-Hulud, T1195, IDE/OIDC", "4 × 4", "16 (High)", "2 × 3", "6 (Medium Est.)", "-63% est."],
            ["T7", "Nation-State APT & OT/ICS Disruption", "Volt/Salt Typhoon, VOLTZITE", "3 × 5", "15 (High)", "2 × 3", "6 (Medium Est.)", "-60% est."],
            ["T8", "Post-Quantum HNDL Crypto Risk", "Shor's vs RSA/ECC; FIPS 203–205", "3 × 4", "12 (High)", "1 × 3", "3 (Low Est.)", "-75% est."],
        ],
        col_widths=[0.40, 1.66, 1.62, 0.56, 0.84, 0.56, 0.78, 0.52],
        caption="Table 4: Consolidated Enterprise Threat Risk Register (Inherent Risk vs. Projected Residual Estimate)",
        anchor="tbl4",
        font_size=7.7,
        cell_pad_v=28,
    )

    add_figure(
        doc,
        "fig3_threat_risk_matrix.png",
        "Figure 3: Enterprise 5×5 Inherent Risk Heatmap (Panel A) and Projected Residual Risk Reduction Estimate Across Threats T1–T8 (Panel B).",
        "fig3",
        width_in=6.45,
    )

    # =======================================================================
    # SECTION 5: STRATEGIC RISK MANAGEMENT & THREAT PREVENTION PLAN
    # =======================================================================
    add_h1(doc, "5. Strategic Risk Management & Threat Prevention Plan", "sec5", page_break=True)
    add_h2(doc, "5.1 Architectural Alignment: NIST CSF 2.0 & CISA ZTMM v2.0", "sec5_1")

    add_body(
        doc,
        "Addressing threats that achieve lateral breakout in 29 minutes (CrowdStrike, 2026) requires replacing disconnected point "
        "tools with an integrated control architecture. Our strategic plan aligns all six functions of NIST CSF 2.0—Govern (GV), "
        "Identify (ID), Protect (PR), Detect (DE), Respond (RS), and Recover (RC) (NIST, 2024a)—across the five pillars of CISA's "
        "Zero Trust Maturity Model v2.0: Identity, Devices, Networks, Applications & Workloads, and Data (CISA, 2023). NIST CSF 2.0 "
        "elevates Govern (GV) as an overarching layer, institutionalizing board risk appetite, AI usage policies, third-party SBOM "
        "assurance, and cryptographic transition mandates."
    )

    add_figure(
        doc,
        "fig4_nist_csf_defense_architecture.png",
        "Figure 4: Integrated Strategic Cyber Defense Architecture Aligning NIST CSF 2.0 (NIST, 2024a) and CISA ZTMM v2.0 (CISA, 2023) Across T1–T8.",
        "fig4",
        width_in=6.9,
    )

    add_h2(doc, "5.2 Seven Core Strategic Initiatives & Actionable Controls", "sec5_2")
    add_body(
        doc,
        "Complex cybersecurity strategies often stall when high-level principles lack concrete engineering ownership. Below, seven "
        "pillar-aligned strategies decompose defense across all eight threats (T1–T8) into verifiable operational steps:"
    )

    strategies = [
        (
            "Strategy S1 — Tiered Risk-Based Vulnerability & EOS Edge Governance (Mitigates T2, T1, T7)",
            "Eliminates the 43-day median KEV patching lag (Verizon Business, 2026) and enforces CISA BOD 26-04 / BOD 26-02 compliance.",
            [
                ("Step 1.1 — Continuous EASM & Management Isolation: ", "Deploy daily External Attack Surface Management (EASM) scanning across public IPs, VPNs, and firewalls; isolate appliance management interfaces from the public internet behind bastion/ZTNA gateways."),
                ("Step 1.2 — BOD 26-04 Four-Factor Scoring & Tiered SLAs: ", "Operationalize CISA BOD 26-04 prioritization across Asset Exposure, KEV Status, Exploit Automation, and Technical Impact—enforcing Tier 1 (3 days + mandatory forensic triage), Tier 2 (3 days), Tier 3 (14 days), and Tier 4 (60 days) SLAs (CISA, 2026b, 2026c)."),
                ("Step 1.3 — BOD 26-02 End-of-Support Edge Retirement: ", "Complete an EOS edge inventory within 90 days, migrate supported appliances off EOS firmware immediately, and replace legacy EOS firewalls/routers within 18 months per BOD 26-02 (CISA, 2026a)."),
            ]
        ),
        (
            "Strategy S2 — Phishing-Resistant Identity, Email Auth & BEC Defense (Mitigates T3, T4, T1)",
            "Neutralizes AiTM session hijacking, ~60% legacy MFA bypass (Obsidian Security, 2025), NHI sprawl, and $3.05B BEC fraud (FBI, 2026).",
            [
                ("Step 2.1 — Universal FIDO2 / WebAuthn Passkeys: ", "Eliminate phishable SMS, TOTP, and push MFA; enforce hardware-bound FIDO2 keys or device-bound passkeys that cryptographically bind sessions to legitimate origin domains."),
                ("Step 2.2 — DMARC p=reject, Anti-Phishing & Out-of-Band BEC Verification: ", "Enforce strict SPF, DKIM, and DMARC (p=reject) with BIMI across all corporate domains, deploy behavioral email/QR-smishing filtering, and mandate dual-channel voice/cryptographic callback verification before any wire transfer or vendor bank-detail change."),
                ("Step 2.3 — Continuous Access Evaluation (CAE), ITDR & Ephemeral NHIs: ", "Bind IdP sessions to device posture, deploy ITDR to revoke hijacked tokens automatically, disable unverified user OAuth consent, and replace static CI/CD/AI-agent keys with short-lived OIDC workload identities."),
            ]
        ),
        (
            "Strategy S3 — Autonomous Speed Detection & 1-10-60 SOAR Containment (Mitigates T1, T2, T3, T7)",
            "Compresses containment inside CrowdStrike's (2026) 29-minute average eCrime breakout window.",
            [
                ("Step 3.1 — Network Detection & Response (NDR) at Edge/Core: ", "Instrument core switches, DMZs, and edge router spans with NDR and NetFlow/Syslog telemetry (where EDR cannot install) to spot unauthorized GRE/IPsec tunnels, ACL/TACACS+ tampering, and east-west scanning."),
                ("Step 3.2 — Behavioral LotL Threat Hunting: ", "Enforce EDR across 100% of endpoints and ESXi/Linux hosts with MITRE ATT&CK behavioral rules (MITRE Corporation, 2025b) catching Living-off-the-Land binaries and malware-free activity."),
                ("Step 3.3 — Automated 1-10-60 SOAR Containment: ", "Target 1-minute detection, 10-minute triage, and ≤15-minute automated host/session isolation via SOAR—capturing the ~$2.0M breach savings associated with mature security automation (IBM Security & Ponemon Institute, 2026)."),
            ]
        ),
        (
            "Strategy S4 — Ransomware Cyber Resilience & Verified Recovery Engineering (Mitigates T1, T7)",
            "Guarantees operational continuity without ransom payment across encryption and wiper events (Sophos, 2026).",
            [
                ("Step 4.1 — Immutable Air-Gapped 3-2-1-1-0 Backups: ", "Enforce 3 copies on 2 media types, 1 offsite, 1 logically air-gapped & object-lock immutable, and 0 untested backups; decouple backup administration completely from Active Directory."),
                ("Step 4.2 — Tier-0 & Hypervisor Isolation: ", "Place Domain Controllers, PKI, and VMware ESXi/vCenter consoles on jump-host VLANs with FIDO2 MFA; restrict SMB/RDP lateral movement via internal segmentation."),
                ("Step 4.3 — Clean-Room Rebuild & Tabletop Drills: ", "Maintain golden-image rebuild runbooks targeting <4-hour Tier-1 RTO, validated through quarterly ransomware and pure-extortion tabletop exercises."),
            ]
        ),
        (
            "Strategy S5 — Software Supply Chain & CI/CD Integrity Assurance (Mitigates T6)",
            "Stops self-propagating package worms (Shai-Hulud), malicious IDE extensions, and pipeline compromises (Sonatype, 2026; Docker & Omdia, 2026).",
            [
                ("Step 5.1 — Hardened Registry Proxy & Install-Time Guardrails: ", "Route npm/PyPI/container dependencies through a private proxy with new-package quarantine delays; disable automatic lifecycle script execution (--ignore-scripts) and monitor install-time behavior."),
                ("Step 5.2 — SLSA Signing, SBOM & Ephemeral Runners: ", "Mandate SLSA Level 2+ provenance signing, automated CycloneDX/SPDX SBOM generation, ephemeral CI runners with short-lived OIDC tokens, and hardware MFA for maintainers."),
                ("Step 5.3 — IDE Extension Allowlisting & AI Slopsquatting Checks: ", "Restrict developer VS Code extensions to vetted allowlists, enforce pre-commit secret scanning, and validate AI-recommended dependencies against verified registry hashes."),
            ]
        ),
        (
            "Strategy S6 — Enterprise AI Governance, LLM Guardrails & Red-Teaming (Mitigates T5, T4)",
            "Eliminates Shadow AI exposure ($5.39M avg cost) and defends against OWASP LLM01–08 / deepfakes (IBM Security, 2026; OWASP Foundation, 2025).",
            [
                ("Step 6.1 — Sanctioned Enterprise AI Gateway & DLP: ", "Provide an approved corporate LLM portal while blocking unsanctioned public AI uploads at the SWG/CASB with automated PII and secret redaction."),
                ("Step 6.2 — OWASP LLM Top 10 & Agent Least Privilege: ", "Sanitize inputs/outputs against prompt injection (LLM01), enforce document-level RBAC in RAG vector stores (LLM08), and require human approval before destructive agent tool calls (LLM06)."),
                ("Step 6.3 — MITRE ATLAS Adversarial Red-Teaming: ", "Embed automated prompt-injection and jailbreak testing (Promptfoo, Garak, PyRIT) mapped to MITRE ATLAS (MITRE Corporation, 2025a) into MLSecOps pipelines."),
            ]
        ),
        (
            "Strategy S7 — IT/OT Convergence Hardening & Post-Quantum Migration (Mitigates T7, T8)",
            "Secures cyber-physical systems (Dragos, 2026; Claroty, 2026) and shields long-shelf-life data from HNDL using NIST PQC standards (NIST, 2024b–d).",
            [
                ("Step 7.1 — Strict Purdue-Model IT/OT Segmentation: ", "Eliminate direct cellular/internet gateways into OT subnets, deploy hardened industrial DMZs with separate OT identities, and instrument passive ICS monitoring."),
                ("Step 7.2 — Cryptographic Bill of Materials (CBOM) Discovery: ", "Inventory all TLS endpoints, PKI, VPNs, HSMs, and code-signing workflows handling long-shelf-life data vulnerable to HNDL interception."),
                ("Step 7.3 — Hybrid Post-Quantum Cryptography Deployment: ", "Roll out crypto-agile TLS 1.3 and VPN upgrades using hybrid ECDH + NIST FIPS 203 (ML-KEM) key exchange and pilot FIPS 204 (ML-DSA) / FIPS 205 (SLH-DSA) code and certificate signing."),
            ]
        ),
    ]

    for title, objective, steps in strategies:
        add_h3(doc, title)
        add_body(doc, objective, bold_prefix="Strategic Objective: ", space_after=2.5)
        for lead, desc in steps:
            add_bullet(doc, lead, desc)

    # =======================================================================
    # SECTION 6: PHASED ROADMAP, ACTION PLAN & KPIS
    # =======================================================================
    add_h1(doc, "6. Phased Implementation Roadmap, Action Plan & Governance KPIs", "sec6", page_break=True)
    add_h2(doc, "6.1 12-Month Four-Phase Execution Matrix", "sec6_1")

    add_body(
        doc,
        "Execution is sequenced across four phases over 12 months so P0 perimeter, backup, DMARC/BEC, and Shadow AI gaps close within "
        "30 days (projected to eliminate ~26% of modeled risk exposure upfront) before zero-trust, supply chain, and PQC initiatives scale."
    )

    add_styled_table(
        doc,
        headers=["Phase & Horizon", "Workstream & Actionable Deliverables", "Priority", "NIST CSF 2.0", "Accountable Owner", "Exit / Success Criterion"],
        rows=[
            ["Phase 1: Immediate\n(Days 0–30)", "W1: Operationalize BOD 26-04 Tier 1/2 (3-day) KEV triage, isolate mgmt UIs & begin BOD 26-02 EOS audit.", "P0", "ID.AM / PR.PS", "SecOps & NetEng", "100% Tier 1/2 KEVs triaged; 0 public mgmt UIs."],
            ["Phase 1: Immediate\n(Days 0–30)", "W2: Enforce offline/immutable 3-2-1-1-0 backups decoupled from AD; run ransomware tabletop.", "P0", "RC.RP / GV.RM", "Infra & CISO", "1st verified clean restore test logged."],
            ["Phase 1: Immediate\n(Days 0–30)", "W3: Enforce DMARC p=reject + wire callback rule; prune stale OAuth/NHIs; launch AI DLP gateway.", "P0", "GV.OC / PR.AA", "IAM, Fin & Gov", "DMARC p=reject live; dormant OAuth pruned."],
            ["Phase 2: Foundational\n(Days 31–90)", "W4: Roll out phishing-resistant FIDO2/WebAuthn MFA across admins, VPN, and workforce.", "P1", "PR.AA", "IAM Lead", "100% privileged & ≥95% user FIDO2."],
            ["Phase 2: Foundational\n(Days 31–90)", "W5: Deploy ITDR & Continuous Access Evaluation (CAE) across Entra ID/Okta and cloud IAM.", "P1", "DE.CM / RS.MI", "SOC & IAM", "Auto-revocation on risky sessions <5m."],
            ["Phase 2: Foundational\n(Days 31–90)", "W6: Instrument core routers/DMZs with NDR; deploy SOAR 1-10-60 host/token isolation playbooks.", "P1", "DE.AE / RS.MA", "SOC Engineering", "MTTC reduced ≤15 min in red-team drill."],
            ["Phase 3: Architectural\n(Months 4–6)", "W7: Enforce private package proxy, --ignore-scripts, SLSA signing, SBOM gates & ephemeral CI OIDC.", "P1", "GV.SC / PR.DS", "AppSec & DevOps", "100% Tier-1 pipelines signed & SBOM."],
            ["Phase 3: Architectural\n(Months 4–6)", "W8: Implement Zero Trust microsegmentation (ZTNA) and hardened Purdue-model IT/OT DMZ.", "P1", "PR.IR / PR.AA", "NetArch & OT", "Zero lateral SMB/RDP paths across tiers."],
            ["Phase 3: Architectural\n(Months 4–6)", "W9: Operationalize OWASP LLM guardrails, RAG RBAC & automated MITRE ATLAS red-teaming.", "P2", "ID.RA / PR.DS", "AI Sec Lead", "Quarterly Promptfoo/Garak pass ≥95%."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W10: Complete enterprise Cryptographic Bill of Materials (CBOM) for long-shelf-life assets.", "P2", "ID.AM / ID.RA", "Crypto & Arch", "100% RSA/ECC crypto inventory mapped."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W11: Deploy hybrid PQC (NIST FIPS 203 ML-KEM) TLS/VPN pilot and FIPS 204 signing readiness.", "P2", "PR.DS", "Crypto & NetEng", "Hybrid PQC live on Tier-1 external APIs."],
            ["Phase 4: Resilience & PQC\n(Months 7–12)", "W12: Complete BOD 26-02 EOS hardware replacement plan & Continuous Threat Exposure Mgmt (CTEM).", "P2", "GV.OV / DE.AE", "CISO & Threat Intel", "Projected Est. Risk Index ≤31 (-68.8% est.)."],
        ],
        col_widths=[1.02, 2.15, 0.48, 0.85, 0.92, 1.52],
        caption="Table 5: Phased 12-Month Strategic Action Plan & Ownership Matrix",
        anchor="tbl5",
        font_size=7.9,
        cell_pad_v=44,
    )

    add_figure(
        doc,
        "fig5_strategic_roadmap_gantt.png",
        "Figure 5: 12-Month Phased Strategic Execution Roadmap (Panel A) and Projected Cumulative Risk Exposure Estimate (Panel B).",
        "fig5",
        width_in=6.85,
    )

    add_h2(doc, "6.2 Executive KRI / KPI Performance Scorecard", "sec6_2", page_break=True)

    add_body(
        doc,
        "Table 6 establishes measurable board Key Risk Indicators (KRIs) and operational Key Performance Indicators (KPIs) comparing "
        "2026 empirical industry baselines against 12-month target SLAs and projected scenario estimates."
    )

    add_styled_table(
        doc,
        headers=["Metric / Governance Indicator", "2026 Industry Baseline", "12-Month Target SLA / Est.", "Measurement Cadence", "Accountable Owner"],
        rows=[
            ["BOD 26-04 Tier 1/2 KEV Latency", "43 days median; 26% compliance (Verizon, 2026)", "≤ 72 hours + Tier-1 forensic triage (CISA, 2026b)", "Weekly / Real-time EASM", "Vulnerability Mgmt Lead"],
            ["Mean Time to Contain (MTTC)", "29 min avg breakout (CrowdStrike, 2026)", "≤ 15 minutes (Automated SOAR)", "Monthly / Purple Team", "SOC Director"],
            ["Phishing-Resistant MFA (FIDO2)", "~60% breached had legacy MFA (Obsidian, 2025)", "100% Privileged; ≥ 98% Workforce", "Bi-weekly IdP Audit", "IAM Architect"],
            ["Phishing / BEC Financial Controls", "~$3.05B BEC losses (FBI, 2026); ~78% phish (ENISA)", "100% DMARC p=reject; 100% wire callback", "Monthly Email/Fin Audit", "SecOps & Finance"],
            ["Non-Human Identity Secret Age", "Unbounded standing keys & dormant OAuth", "≤ 24 hrs (Ephemeral OIDC); 0 stale OAuth", "Continuous Secrets Scan", "Cloud / DevSecOps Lead"],
            ["Immutable Backup Recovery RTO", "3.87 weeks healthcare disruption (Sophos, 2026)", "≤ 4 hours RTO (Tier-1); 100% clean tests", "Quarterly Clean-Room Drill", "Infrastructure Lead"],
            ["Signed CI/CD & SBOM Coverage", "77% orgs hit by supply chain (Docker & Omdia, 2026)", "100% production builds SLSA-signed", "Every Release Gate", "AppSec / Platform Lead"],
            ["Shadow AI / LLM DLP Enforcement", "$5.39M avg cost (IBM Security, 2026)", "< 1% unapproved AI traffic; 100% DLP block", "Monthly SWG/CASB Log", "AI Governance Officer"],
            ["Composite Risk Index (Est.)", "100 (Inherent Score 144 / 200 across T1–T8)", "≤ 31 Est. (45 / 200; -68.8% projected est.)", "Quarterly Board Review", "CISO"],
        ],
        col_widths=[1.75, 1.65, 1.60, 0.98, 0.96],
        caption="Table 6: Strategic Governance KPI & KRI Target Scorecard",
        anchor="tbl6",
        font_size=8.0,
        cell_pad_v=46,
        trailing_space=False,
    )

    # =======================================================================
    # SECTION 7: CONCLUSION
    # =======================================================================
    add_h1(doc, "7. Conclusion", "sec7", page_break=True)

    add_body(
        doc,
        "Empirical telemetry from 2025–2026 demonstrates that cyber adversaries have achieved structural speed and scale advantages: "
        "internet-facing vulnerability exploitation is now the #1 initial access path at 31% (Verizon Business, 2026), eCrime lateral "
        "breakout averages just 29 minutes (CrowdStrike, 2026), AI-enabled breaches and Shadow AI drive record breach costs of "
        "$4.99M–$11.50M (IBM Security & Ponemon Institute, 2026), BEC and phishing impose ~$3.05B in annual losses (FBI, 2026), "
        "supply chain worms affect 77% of enterprises (Docker & Omdia, 2026), and state actors embed across critical infrastructure "
        "while harvesting encrypted communications ahead of quantum decryption (CISA, 2025; NIST, 2024b)."
    )
    add_body(
        doc,
        "Closing these gaps requires moving beyond static CVSS patching and legacy MFA toward integrated NIST CSF 2.0 (NIST, 2024a) "
        "and CISA ZTMM v2.0 (CISA, 2023) execution: tiered BOD 26-04 / BOD 26-02 edge governance (CISA, 2026a, 2026b), universal "
        "FIDO2 passkeys, DMARC p=reject with out-of-band BEC authorization, 1-10-60 SOAR/NDR containment, immutable 3-2-1-1-0 "
        "backups, SLSA/SBOM CI/CD gates, OWASP/MITRE ATLAS AI guardrails, and hybrid FIPS 203/204 PQC migration. Under analyst "
        "scenario modeling (NIST, 2012), executing this 12-month roadmap delivers a projected estimate of ~68.8% composite risk "
        "reduction, establishing measurable, audit-ready cyber resilience."
    )

    # =======================================================================
    # SECTION 8: REFERENCES (APA 7TH EDITION WITH CLICKABLE URLS)
    # =======================================================================
    add_h1(doc, "8. References (APA 7th Edition)", "sec8", page_break=True)

    apa_refs = [
        ("Claroty. (2026). ", "State of CPS security: OT/ICS & XIoT threat intelligence research", ". ", "https://claroty.com/"),
        ("Coveware. (2025). ", "Quarterly ransomware marketplace reports", ". ", "https://coveware.com/blog"),
        ("CrowdStrike. (2026). ", "2026 global threat report", ". ", "https://www.crowdstrike.com/global-threat-report/"),
        ("Cybersecurity and Infrastructure Security Agency. (2023). ", "Zero trust maturity model", " (Version 2.0). U.S. Department of Homeland Security. ", "https://www.cisa.gov/sites/default/files/2023-04/zero_trust_maturity_model_v2_508c.pdf"),
        ("Cybersecurity and Infrastructure Security Agency. (2025). ", "China cyber threat overview and advisories (Volt Typhoon & Salt Typhoon)", ". U.S. Department of Homeland Security. ", "https://www.cisa.gov/topics/cybersecurity-best-practices/unknown-threats/china-cyber-threats"),
        ("Cybersecurity and Infrastructure Security Agency. (2026a, February 5). ", "Binding Operational Directive 26-02: Mitigating risk from end-of-support edge devices", ". U.S. Department of Homeland Security. ", "https://www.cisa.gov/news-events/directives/bod-26-02"),
        ("Cybersecurity and Infrastructure Security Agency. (2026b, June 10). ", "Binding Operational Directive 26-04: Prioritizing security updates based on risk", ". U.S. Department of Homeland Security. ", "https://www.cisa.gov/news-events/directives/bod-26-04"),
        ("Cybersecurity and Infrastructure Security Agency. (2026c). ", "Known exploited vulnerabilities (KEV) catalog", ". U.S. Department of Homeland Security. ", "https://www.cisa.gov/known-exploited-vulnerabilities-catalog"),
        ("Docker & Omdia. (2026). ", "Software supply chain security: Key findings from Omdia's 2026 report", ". Docker. ", "https://www.docker.com/resources/omdia-software-supply-chain-security-report/"),
        ("Dragos. (2026). ", "OT cybersecurity year in review", ". ", "https://www.dragos.com/ot-cybersecurity-year-in-review/"),
        ("European Union Agency for Cybersecurity. (2025). ", "ENISA threat landscape", ". ", "https://www.enisa.europa.eu/topics/threat-landscape"),
        ("Federal Bureau of Investigation. (2025). ", "2024 internet crime report", ". Internet Crime Complaint Center (IC3). ", "https://www.ic3.gov/Home/AnnualReports"),
        ("Federal Bureau of Investigation. (2026). ", "2025 internet crime report", ". Internet Crime Complaint Center (IC3). ", "https://www.ic3.gov/Home/AnnualReports"),
        ("IBM Security & Ponemon Institute. (2025). ", "Cost of a data breach report 2025", ". IBM Corporation. ", "https://www.ibm.com/reports/cost-of-a-data-breach"),
        ("IBM Security & Ponemon Institute. (2026). ", "Cost of a data breach report 2026", ". IBM Corporation. ", "https://www.ibm.com/reports/cost-of-a-data-breach"),
        ("MITRE Corporation. (2025a). ", "MITRE ATLAS: Adversarial threat landscape for artificial-intelligence systems", ". ", "https://atlas.mitre.org/"),
        ("MITRE Corporation. (2025b). ", "MITRE ATT&CK enterprise and ICS knowledge bases", ". ", "https://attack.mitre.org/"),
        ("National Institute of Standards and Technology. (2012). ", "Guide for conducting risk assessments", " (NIST Special Publication No. 800-30, Rev. 1). U.S. Department of Commerce. ", "https://csrc.nist.gov/pubs/sp/800/30/r1/final"),
        ("National Institute of Standards and Technology. (2024a). ", "The NIST cybersecurity framework (CSF) 2.0", " (NIST CSWP 29). U.S. Department of Commerce. ", "https://csrc.nist.gov/pubs/csw/2/final"),
        ("National Institute of Standards and Technology. (2024b). ", "Module-lattice-based key-encapsulation mechanism standard", " (FIPS PUB 203). U.S. Department of Commerce. ", "https://csrc.nist.gov/pubs/fips/203/final"),
        ("National Institute of Standards and Technology. (2024c). ", "Module-lattice-based digital signature standard", " (FIPS PUB 204). U.S. Department of Commerce. ", "https://csrc.nist.gov/pubs/fips/204/final"),
        ("National Institute of Standards and Technology. (2024d). ", "Stateless hash-based digital signature standard", " (FIPS PUB 205). U.S. Department of Commerce. ", "https://csrc.nist.gov/pubs/fips/205/final"),
        ("Obsidian Security. (2025). ", "SaaS and cloud identity threat landscape research", ". ", "https://www.obsidiansecurity.com/"),
        ("OWASP Foundation. (2025). ", "OWASP top 10 for large language model applications (2025 release)", ". ", "https://genai.owasp.org/llm-top-10/"),
        ("SecurityScorecard. (2026). ", "2026 supply chain cybersecurity trends report", ". ", "https://securityscorecard.com/resources/reports/supply-chain-cybersecurity-trends-report/"),
        ("Sonatype. (2026). ", "State of the software supply chain report", ". ", "https://www.sonatype.com/resources/state-of-the-software-supply-chain"),
        ("Sophos. (2026). ", "The state of ransomware 2026", ". ", "https://www.sophos.com/en-us/content/state-of-ransomware"),
        ("Verizon Business. (2025). ", "2025 data breach investigations report (DBIR)", ". ", "https://www.verizon.com/business/resources/reports/dbir/"),
        ("Verizon Business. (2026). ", "2026 data breach investigations report (DBIR)", ". ", "https://www.verizon.com/business/resources/reports/dbir/"),
    ]

    for prefix, italic_title, middle, url in apa_refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        p.paragraph_format.space_after = Pt(2.6)
        p.paragraph_format.line_spacing = 1.09

        r1 = p.add_run(prefix)
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = RGB_DARK

        r2 = p.add_run(italic_title)
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.5)
        r2.font.italic = True
        r2.font.color.rgb = RGB_DARK

        r3 = p.add_run(middle)
        r3.font.name = "Calibri"
        r3.font.size = Pt(8.5)
        r3.font.color.rgb = RGB_DARK

        add_external_hyperlink(p, url, url, font_size=8.5)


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
