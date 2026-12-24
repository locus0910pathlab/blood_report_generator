from __future__ import annotations

import copy
import csv
import io
import os
import re
import tempfile
import zipfile
from datetime import date
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from PIL import Image, ImageDraw, ImageFont

from .models import CsvParseResponse, CsvRowPreview, PatientRecord, normalize_blood_group

BASE_DIR = Path(__file__).resolve().parent.parent


def _resolve_templates_dir() -> Path:
    if os.environ.get("VERCEL") or os.environ.get("VERCEL_ENV"):
        return Path(tempfile.gettempdir()) / "locus_templates"
    candidate = BASE_DIR / "templates"
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        probe = candidate / ".write_test"
        probe.touch()
        probe.unlink()
        return candidate
    except OSError:
        return Path(tempfile.gettempdir()) / "locus_templates"


TEMPLATES_DIR = _resolve_templates_dir()
ASSETS_DIR = BASE_DIR / "assets"
DEFAULT_TEMPLATE_PATH = TEMPLATES_DIR / "locus_pathology_default_v4.docx"
CUSTOM_TEMPLATE_PATH = TEMPLATES_DIR / "custom_template.docx"
DROPIN_TEMPLATE_PATH = TEMPLATES_DIR / "blood_group_report_100_copies.docx"

LOGO_ASSET = ASSETS_DIR / "locus_logo.png"
BARCODE_DIRECT_ASSET = ASSETS_DIR / "barcode_direct.png"
QR_ASSET = ASSETS_DIR / "authenticity_qr.png"
SIGNATURE_ONLY_ASSET = ASSETS_DIR / "signature_only.png"
WATERMARK_ASSET = ASSETS_DIR / "locus_watermark.png"
FOOTER_ASSET = ASSETS_DIR / "locus_footer.png"

CLINICAL_SIGNIFICANCE_TEXT = (
    "The slide method is a simple, rapid and commonly used technique for determining a person's ABO and Rh blood "
    "group. It is based on the agglutination reaction between red blood cell antigens and their corresponding antisera (Anti-"
    "A, Anti-B and Anti-D). The presence or absence of agglutination helps identify the blood group. This method is quick, "
    "easy to perform and requires minimal equipment."
)
METHOD_TEXT = "Monoclonal blood grouping (Agglutination test) by slide method"

PLACEHOLDER_ALIASES: dict[str, list[str]] = {
    "name": [
        "{{name}}",
        "{{patient_name}}",
        "{{patient name}}",
        "{{full_name}}",
        "{name}",
        "{patient_name}",
        "[name]",
        "[patient_name]",
        "<name>",
    ],
    "age_gender": [
        "{{age_gender}}",
        "{{age / gender}}",
    ],
    "age": [
        "{{age}}",
        "{{patient_age}}",
        "{{patient age}}",
        "{age}",
        "{patient_age}",
        "[age]",
        "[patient_age]",
        "<age>",
    ],
    "gender": [
        "{{gender}}",
        "{gender}",
    ],
    "blood_group": [
        "{{blood_group}}",
        "{{bloodgroup}}",
        "{{blood group}}",
        "{{blood_type}}",
        "{{bg}}",
        "{blood_group}",
        "{bloodgroup}",
        "[blood_group]",
        "[blood group]",
        "<blood_group>",
    ],
    "referral_doctor": [
        "{{referral_doctor}}",
        "{referral_doctor}",
    ],
    "patient_type": [
        "{{patient_type}}",
        "{patient_type}",
    ],
    "sample_id": [
        "{{sample_id}}",
        "{{sample id}}",
        "{sample_id}",
        "[sample_id]",
    ],
    "collection_date": [
        "{{collection_date}}",
        "{collection_date}",
    ],
    "reporting_date": [
        "{{reporting_date}}",
        "{{report_date}}",
        "{{date}}",
        "{reporting_date}",
        "{report_date}",
        "{date}",
        "[date]",
    ],
    "test_title": [
        "{{test_title}}",
    ],
    "test_description": [
        "{{test_description}}",
    ],
    "test_value": [
        "{{test_value}}",
    ],
    "test_unit": [
        "{{test_unit}}",
    ],
    "reference_range": [
        "{{reference_range}}",
    ],
    "note_body": [
        "{{note_body}}",
    ],
}

# Minimal Code 128B encoding table (patterns of bar/space widths for values 0..106)
_CODE128_PATTERNS = [
    "212222","222122","222221","121223","121322","131222","122213","122312","132212","221213",
    "221312","231212","112232","122132","122231","113222","123122","123221","223211","221132",
    "221231","213212","223112","312131","311222","321122","321221","312212","322112","322211",
    "212123","212321","232121","111323","131123","131321","112313","132113","132311","211313",
    "231113","231311","112133","112331","132131","113123","113321","133121","313121","211331",
    "231131","213113","213311","213131","311123","311321","331121","312113","312311","332111",
    "314111","221411","431111","111224","111422","121124","121421","141122","141221","112214",
    "112412","122114","122411","142112","142211","241211","221114","413111","241112","134111",
    "111242","121142","121241","114212","124112","124211","411212","421112","421211","212141",
    "214121","412121","111143","111341","131141","114113","114311","411113","411311","113141",
    "114131","311141","411131","211412","211214","211232","2331112",
]


def _render_barcode_png(value: str) -> bytes:
    """Render a crisp Code 128B barcode PNG with text centered underneath."""
    clean_val = (value or "433").strip()
    if clean_val == "433" and BARCODE_DIRECT_ASSET.exists():
        return BARCODE_DIRECT_ASSET.read_bytes()

    codes = [104]  # Start Code B
    for ch in clean_val:
        code = ord(ch) - 32
        if 0 <= code <= 94:
            codes.append(code)
    checksum = codes[0]
    for idx, c in enumerate(codes[1:], start=1):
        checksum += idx * c
    codes.append(checksum % 103)
    codes.append(106)  # Stop

    modules: list[int] = []
    for c in codes:
        pat = _CODE128_PATTERNS[c]
        is_bar = True
        for digit in pat:
            modules.extend([1 if is_bar else 0] * int(digit))
            is_bar = not is_bar

    scale_x = 2
    quiet = 8
    bar_h = 38
    w = (len(modules) + quiet * 2) * scale_x
    h = bar_h + 18
    img = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    for idx, bit in enumerate(modules):
        if bit:
            x0 = (idx + quiet) * scale_x
            draw.rectangle([x0, 2, x0 + scale_x - 1, bar_h], fill=(0, 0, 0, 255))

    font = ImageFont.load_default()
    bbox = draw.textbbox((0, 0), clean_val, font=font)
    tw = bbox[2] - bbox[0]
    draw.text(((w - tw) / 2, bar_h + 2), clean_val, fill=(0, 0, 0, 255), font=font)

    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def _remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_fixed_table_widths(table, col_widths: list) -> None:
    """Enforce exact column widths in both Microsoft Word and docx-preview."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    total_dxa = sum(int(round(w.twips)) for w in col_widths)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None:
        tblPr.remove(tblW)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is not None:
        tblPr.remove(tblLayout)
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    tblGrid = table._tbl.tblGrid
    for gridCol in list(tblGrid):
        tblGrid.remove(gridCol)
    for w in col_widths:
        gridCol = OxmlElement("w:gridCol")
        gridCol.set(qn("w:w"), str(int(round(w.twips))))
        tblGrid.append(gridCol)

    for idx, w in enumerate(col_widths):
        table.columns[idx].width = w
    for row in table.rows:
        for idx, w in enumerate(col_widths):
            row.cells[idx].width = w


def _set_cell_margins(cell, top: int = 20, bottom: int = 20, left: int = 20, right: int = 20) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_cell_bottom_border(cell, color: str = "000000", sz: str = "8") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="none"/>'
        '<w:left w:val="none"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        '<w:right w:val="none"/>'
        "</w:tcBorders>"
    )
    tcPr.append(tcBorders)


def _add_paragraph_border(paragraph, top: bool = False, bottom: bool = False, color: str = "000000", sz: str = "10") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    top_xml = f'<w:top w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/>' if top else ""
    bot_xml = f'<w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/>' if bottom else ""
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}>{top_xml}{bot_xml}</w:pBdr>')
    pPr.append(pBdr)


def _add_behind_watermark_to_header(section) -> None:
    """Place the faint LOCUS PATHOLOGY LAB watermark centered behind document content."""
    if not WATERMARK_ASSET.exists():
        return

    header = section.header
    p = header.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    # Add inline first so python-docx registers the image relationship & blip
    inline_shape = run.add_picture(str(WATERMARK_ASSET), width=Inches(5.35))

    # Convert inline drawing to behindDoc floating anchor centered on A4 page
    inline = inline_shape._inline
    extent = inline.find(qn("wp:extent"))
    cx = int(extent.get("cx"))
    cy = int(extent.get("cy"))
    graphic = inline.find(qn("a:graphic"))
    doc_pr = inline.find(qn("wp:docPr"))
    c_nv_pr = inline.find(qn("wp:cNvGraphicFramePr"))

    # Position relative to margin so both Microsoft Word and docx-preview center it on the A4 page:
    # Page center (4.135 in) - half watermark (2.675 in) - left_margin (0.57 in) = 0.89 in
    pos_x = int(0.89 * 914400)
    pos_y = int(4.82 * 914400)

    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp")} distT="0" distB="0" distL="0" distR="0" '
        'simplePos="0" relativeHeight="251658240" behindDoc="1" locked="0" '
        'layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="margin"><wp:posOffset>{pos_x}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="margin"><wp:posOffset>{pos_y}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        "</wp:anchor>"
    )
    anchor.append(copy.deepcopy(doc_pr))
    if c_nv_pr is not None:
        anchor.append(copy.deepcopy(c_nv_pr))
    anchor.append(copy.deepcopy(graphic))

    drawing = inline.getparent()
    drawing.remove(inline)
    drawing.append(anchor)


def ensure_default_template() -> Path:
    """Build the exact Locus Pathology Lab Word template matching blood_group_reports_with_locus_letterhead_274.pdf."""
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    if DEFAULT_TEMPLATE_PATH.exists():
        return DEFAULT_TEMPLATE_PATH

    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.27)   # A4
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.17)
    section.bottom_margin = Inches(0.14)
    section.left_margin = Inches(0.57)
    section.right_margin = Inches(0.40)
    section.header_distance = Inches(0.10)
    section.footer_distance = Inches(0.00)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    _add_behind_watermark_to_header(section)

    # Top-left LOCUS PATHOLOGY LAB logo
    p_logo = doc.add_paragraph()
    p_logo.paragraph_format.left_indent = Inches(-0.32)
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(28)
    if LOGO_ASSET.exists():
        p_logo.add_run().add_picture(str(LOGO_ASSET), width=Inches(2.69))

    # Patient Info Block (3 columns, 3 rows, borderless, fixed widths)
    # Col 0: Left patient info | Col 1: Right labels | Col 2: Right ': value'
    info_tbl = doc.add_table(rows=3, cols=3)
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _remove_table_borders(info_tbl)

    col_w = [Inches(4.85), Inches(1.12), Inches(1.33)]
    _set_fixed_table_widths(info_tbl, col_w)

    # Row 0: Patient Name | Age | : 13 Years
    c00 = info_tbl.cell(0, 0)
    _set_cell_margins(c00, top=15, bottom=35, left=0, right=15)
    p00 = c00.paragraphs[0]
    p00.paragraph_format.space_after = Pt(0)
    r = p00.add_run("Patient Name : ")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    rv = p00.add_run("{{name}}")
    rv.font.name = "Times New Roman"
    rv.font.size = Pt(10)

    c01 = info_tbl.cell(0, 1)
    _set_cell_margins(c01, top=15, bottom=35, left=0, right=4)
    p01 = c01.paragraphs[0]
    p01.paragraph_format.space_after = Pt(0)
    r = p01.add_run("Age")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)

    c02 = info_tbl.cell(0, 2)
    _set_cell_margins(c02, top=15, bottom=35, left=0, right=0)
    p02 = c02.paragraphs[0]
    p02.paragraph_format.space_after = Pt(0)
    rc0 = p02.add_run(": ")
    rc0.bold = True
    rc0.font.name = "Times New Roman"
    rc0.font.size = Pt(10)
    rv = p02.add_run("{{age}}")
    rv.font.name = "Times New Roman"
    rv.font.size = Pt(10)

    # Row 1: Referral Doctor | Collection Date | : 27/11/2026
    c10 = info_tbl.cell(1, 0)
    _set_cell_margins(c10, top=15, bottom=35, left=0, right=15)
    p10 = c10.paragraphs[0]
    p10.paragraph_format.space_after = Pt(0)
    r = p10.add_run("Referral Doctor: ")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    rv = p10.add_run("{{referral_doctor}}")
    rv.font.name = "Times New Roman"
    rv.font.size = Pt(10)

    c11 = info_tbl.cell(1, 1)
    _set_cell_margins(c11, top=15, bottom=35, left=0, right=4)
    p11 = c11.paragraphs[0]
    p11.paragraph_format.space_after = Pt(0)
    r = p11.add_run("Collection Date")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)

    c12 = info_tbl.cell(1, 2)
    _set_cell_margins(c12, top=15, bottom=35, left=0, right=0)
    p12 = c12.paragraphs[0]
    p12.paragraph_format.space_after = Pt(0)
    rc1 = p12.add_run(": ")
    rc1.bold = True
    rc1.font.name = "Times New Roman"
    rc1.font.size = Pt(10)
    rv = p12.add_run("{{collection_date}}")
    rv.font.name = "Times New Roman"
    rv.font.size = Pt(10)

    # Row 2: Pt.Type / ID : Direct/ [barcode] | (empty) | (empty)
    c20 = info_tbl.cell(2, 0)
    c20.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(c20, top=15, bottom=25, left=0, right=15)
    p20 = c20.paragraphs[0]
    p20.paragraph_format.space_after = Pt(0)
    r = p20.add_run("Pt.Type / ID : ")
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    rv = p20.add_run("{{patient_type}}/ ")
    rv.font.name = "Times New Roman"
    rv.font.size = Pt(10)
    if BARCODE_DIRECT_ASSET.exists():
        r_bc = p20.add_run()
        r_bc.add_picture(str(BARCODE_DIRECT_ASSET), width=Inches(0.86), height=Inches(0.18))
        rPr = r_bc._r.get_or_add_rPr()
        rPr.append(parse_xml(f'<w:position {nsdecls("w")} w:val="-5"/>'))

    for col_idx in (1, 2):
        _set_cell_margins(info_tbl.cell(2, col_idx), top=15, bottom=25, left=0, right=0)

    # Centered Title ("BLOOD GROUP") framed with top and bottom horizontal lines
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(14)
    p_title.paragraph_format.space_after = Pt(4)
    _add_paragraph_border(p_title, top=True, bottom=True, color="000000", sz="8")
    r_title = p_title.add_run("{{test_title}}")
    r_title.bold = True
    r_title.font.name = "Times New Roman"
    r_title.font.size = Pt(10)

    # 4-Column Results Table (Test Description | Value(s) | Unit | Reference Range)
    res_tbl = doc.add_table(rows=2, cols=4)
    res_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    res_tbl.autofit = False
    _remove_table_borders(res_tbl)

    res_widths = [Inches(2.92), Inches(1.39), Inches(0.81), Inches(2.18)]
    _set_fixed_table_widths(res_tbl, res_widths)
    headers = ["Test Description", "Value(s)", "Unit", "Reference Range"]
    for c_idx, h_text in enumerate(headers):
        cell = res_tbl.cell(0, c_idx)
        cell.width = res_widths[c_idx]
        _set_cell_margins(cell, top=20, bottom=35, left=0, right=10)
        _set_cell_bottom_border(cell, color="000000", sz="8")
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)

    row_cells = [
        ("{{test_description}}", True),
        ("{{test_value}}", False),
        ("{{test_unit}}", False),
        ("{{reference_range}}", False),
    ]
    for c_idx, (p_text, is_bold) in enumerate(row_cells):
        cell = res_tbl.cell(1, c_idx)
        cell.width = res_widths[c_idx]
        _set_cell_margins(cell, top=40, bottom=40, left=0, right=10)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(p_text)
        r.bold = is_bold
        r.font.name = "Times New Roman"
        r.font.size = Pt(10)

    # Clinical Significance section
    p_cs_hdr = doc.add_paragraph()
    p_cs_hdr.paragraph_format.space_before = Pt(8)
    p_cs_hdr.paragraph_format.space_after = Pt(0)
    r_csh = p_cs_hdr.add_run("Clinical Significance:")
    r_csh.bold = True
    r_csh.font.name = "Times New Roman"
    r_csh.font.size = Pt(10)

    p_cs_body = doc.add_paragraph()
    p_cs_body.paragraph_format.space_before = Pt(0)
    p_cs_body.paragraph_format.space_after = Pt(8)
    p_cs_body.paragraph_format.line_spacing = 1.15
    r_csb = p_cs_body.add_run(CLINICAL_SIGNIFICANCE_TEXT)
    r_csb.font.name = "Arial"
    r_csb.font.size = Pt(10)

    # METHOD section
    p_m_hdr = doc.add_paragraph()
    p_m_hdr.paragraph_format.space_before = Pt(4)
    p_m_hdr.paragraph_format.space_after = Pt(0)
    r_mh = p_m_hdr.add_run("METHOD :")
    r_mh.bold = True
    r_mh.font.name = "Times New Roman"
    r_mh.font.size = Pt(10)

    p_m_body = doc.add_paragraph()
    p_m_body.paragraph_format.space_before = Pt(0)
    p_m_body.paragraph_format.space_after = Pt(2)
    r_mb = p_m_body.add_run(METHOD_TEXT)
    r_mb.font.name = "Arial"
    r_mb.font.size = Pt(10)

    # 2pt spacer rule paragraph so both Word and docx-preview show a clean ~2px gap above the line
    p_m_rule = doc.add_paragraph()
    p_m_rule.paragraph_format.space_before = Pt(0)
    p_m_rule.paragraph_format.space_after = Pt(12)
    p_m_rule.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p_m_rule.paragraph_format.line_spacing = Pt(2)
    _add_paragraph_border(p_m_rule, bottom=True, color="000000", sz="8")
    r_rule = p_m_rule.add_run(" ")
    r_rule.font.size = Pt(1)

    # **END OF REPORT**
    p_eor = doc.add_paragraph()
    p_eor.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_eor.paragraph_format.space_before = Pt(2)
    p_eor.paragraph_format.space_after = Pt(16)
    r_eor = p_eor.add_run("**END OF REPORT**")
    r_eor.font.name = "Times New Roman"
    r_eor.font.size = Pt(10)

    # Bottom 3-column signature/verification row (Checked By | Authenticity Check QR | Consultant Pathologist)
    sig_tbl = doc.add_table(rows=1, cols=3)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _remove_table_borders(sig_tbl)
    _set_fixed_table_widths(sig_tbl, [Inches(2.25), Inches(2.75), Inches(2.30)])

    # Col 0: Checked By
    chk_cell = sig_tbl.cell(0, 0)
    chk_cell.width = Inches(2.25)
    _set_cell_margins(chk_cell, top=180, bottom=20, left=0, right=10)
    p_chk = chk_cell.paragraphs[0]
    p_chk.paragraph_format.left_indent = Inches(0.52)
    p_chk.paragraph_format.space_before = Pt(26)
    p_chk.paragraph_format.space_after = Pt(0)
    r_chk = p_chk.add_run("Checked By")
    r_chk.bold = True
    r_chk.font.name = "Times New Roman"
    r_chk.font.size = Pt(10)

    # Col 1: Authenticity Check QR
    qr_cell = sig_tbl.cell(0, 1)
    qr_cell.width = Inches(2.75)
    _set_cell_margins(qr_cell, top=20, bottom=20, left=10, right=10)
    p_qr = qr_cell.paragraphs[0]
    p_qr.paragraph_format.left_indent = Inches(0.24)
    p_qr.paragraph_format.space_before = Pt(0)
    p_qr.paragraph_format.space_after = Pt(3)
    if QR_ASSET.exists():
        p_qr.add_run().add_picture(str(QR_ASSET), width=Inches(0.45))

    p_qr_lbl = qr_cell.add_paragraph()
    p_qr_lbl.paragraph_format.left_indent = Inches(0.0)
    p_qr_lbl.paragraph_format.space_before = Pt(0)
    p_qr_lbl.paragraph_format.space_after = Pt(0)
    r_ql = p_qr_lbl.add_run("Authenticity Check")
    r_ql.font.name = "Times New Roman"
    r_ql.font.size = Pt(9)

    # Col 2: Signature + Pathologist details
    sig_cell = sig_tbl.cell(0, 2)
    sig_cell.width = Inches(2.30)
    _set_cell_margins(sig_cell, top=60, bottom=20, left=10, right=0)

    p_sig_img = sig_cell.paragraphs[0]
    p_sig_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sig_img.paragraph_format.space_before = Pt(0)
    p_sig_img.paragraph_format.space_after = Pt(0)
    if SIGNATURE_ONLY_ASSET.exists():
        p_sig_img.add_run().add_picture(str(SIGNATURE_ONLY_ASSET), width=Inches(1.05))

    for text_line, is_bold, pt_size, sp_before in [
        ("Consultant Pathologist", False, 9, 0),
        ("Dr. Rajashree", True, 10, 0),
        ("Deshmukh(Dhavale)", True, 10, 0),
        ("MBBS MD ( Pathology)", False, 9, 4),
        ("Reg No. 2003010243", False, 9, 3),
    ]:
        pl = sig_cell.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pl.paragraph_format.space_before = Pt(sp_before)
        pl.paragraph_format.space_after = Pt(0)
        rl = pl.add_run(text_line)
        rl.bold = is_bold
        rl.font.name = "Times New Roman"
        rl.font.size = Pt(pt_size)

    # Full-bleed Bottom Footer Image (includes Page 1 of 1 and contact info)
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.paragraph_format.left_indent = Inches(-0.57)
    fp.paragraph_format.right_indent = Inches(-0.40)
    fp.paragraph_format.space_before = Pt(0)
    fp.paragraph_format.space_after = Pt(0)
    if FOOTER_ASSET.exists():
        fp.add_run().add_picture(str(FOOTER_ASSET), width=Inches(8.27))

    doc.save(DEFAULT_TEMPLATE_PATH)
    return DEFAULT_TEMPLATE_PATH


def get_active_template_path() -> tuple[Path, str]:
    """Return (path, mode) where mode is 'custom' or 'default'."""
    if CUSTOM_TEMPLATE_PATH.exists():
        return CUSTOM_TEMPLATE_PATH, "custom"
    if DROPIN_TEMPLATE_PATH.exists():
        return DROPIN_TEMPLATE_PATH, "custom"
    return ensure_default_template(), "default"


def _iter_all_paragraphs(doc: Document) -> Iterable:
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        yield from _iter_table_paragraphs(table)
    for section in doc.sections:
        for container in (section.header, section.footer):
            for p in container.paragraphs:
                yield p
            for table in container.tables:
                yield from _iter_table_paragraphs(table)


def _iter_table_paragraphs(table) -> Iterable:
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                yield p
            for nested in cell.tables:
                yield from _iter_table_paragraphs(nested)


def _replace_in_paragraph_runs(paragraph, mapping: dict[str, str]) -> int:
    """Replace placeholders inside paragraph runs while preserving formatting even across split runs."""
    runs = paragraph.runs
    if not runs:
        return 0

    replaced_count = 0
    alias_to_value: dict[str, str] = {}
    for field, aliases in PLACEHOLDER_ALIASES.items():
        val = mapping.get(field, "")
        for alias in aliases:
            alias_to_value[alias.lower()] = val

    sorted_aliases = sorted(alias_to_value.keys(), key=len, reverse=True)
    pattern = re.compile("|".join(re.escape(a) for a in sorted_aliases), re.IGNORECASE)

    while True:
        full_text = "".join(r.text for r in runs)
        match = pattern.search(full_text)
        if not match:
            break

        start, end = match.span()
        replacement = alias_to_value[match.group(0).lower()]
        replaced_count += 1

        pos = 0
        for run in runs:
            r_len = len(run.text)
            r_start = pos
            r_end = pos + r_len
            pos = r_end

            if r_end <= start or r_start >= end:
                continue

            prefix = run.text[: max(0, start - r_start)]
            suffix = run.text[max(0, end - r_start) :]
            if r_start <= start < r_end:
                run.text = prefix + replacement + suffix
            else:
                run.text = suffix

    return replaced_count


def _apply_label_fallback(doc: Document, mapping: dict[str, str]) -> None:
    label_patterns = {
        "name": re.compile(r"^\s*(patient\s*name|full\s*name|name)\s*:?\s*$", re.IGNORECASE),
        "age": re.compile(r"^\s*(patient\s*age|age)\s*:?\s*$", re.IGNORECASE),
        "blood_group": re.compile(r"^\s*(blood\s*group|blood\s*type|abo\s*/?\s*rh|result)\s*:?\s*$", re.IGNORECASE),
    }
    inline_patterns = {
        "name": re.compile(r"^(\s*(?:patient\s*name|full\s*name|name)\s*[:\-]\s*)(.*)$", re.IGNORECASE),
        "age": re.compile(r"^(\s*(?:patient\s*age|age)\s*[:\-]\s*)(.*)$", re.IGNORECASE),
        "blood_group": re.compile(r"^(\s*(?:blood\s*group|blood\s*type)\s*[:\-]\s*)(.*)$", re.IGNORECASE),
    }

    for table in doc.tables:
        for row in table.rows:
            cells = row.cells
            for idx, cell in enumerate(cells):
                cell_text = cell.text.strip()
                for field, pat in label_patterns.items():
                    if pat.match(cell_text) and idx + 1 < len(cells):
                        target = cells[idx + 1]
                        if target.paragraphs:
                            p = target.paragraphs[0]
                            if p.runs:
                                p.runs[0].text = mapping[field]
                                for extra in p.runs[1:]:
                                    extra.text = ""
                            else:
                                p.text = mapping[field]

    for p in _iter_all_paragraphs(doc):
        txt = p.text
        for field, pat in inline_patterns.items():
            m = pat.match(txt)
            if m:
                new_text = m.group(1) + mapping[field]
                if p.runs:
                    p.runs[0].text = new_text
                    for extra in p.runs[1:]:
                        extra.text = ""
                else:
                    p.text = new_text
                break


def _count_page_breaks(doc: Document) -> int:
    count = 0
    for elem in doc.element.body:
        xml_str = elem.xml
        if 'w:type="page"' in xml_str or "w:pageBreakBefore" in xml_str:
            count += 1
    return count


def _trim_to_first_copy_if_multi(doc: Document) -> None:
    if _count_page_breaks(doc) < 3:
        return

    body = doc.element.body
    children = list(body)
    cut_index = None
    for idx, child in enumerate(children):
        if child.tag == qn("w:sectPr"):
            continue
        xml_str = child.xml
        if 'w:type="page"' in xml_str or "w:pageBreakBefore" in xml_str:
            cut_index = idx
            break

    if cut_index is not None:
        for child in children[cut_index:]:
            if child.tag != qn("w:sectPr"):
                body.remove(child)


def inspect_template(path: Path | None = None) -> tuple[str, list[str], int]:
    if path is None:
        path, mode = get_active_template_path()
    else:
        mode = "custom" if path != DEFAULT_TEMPLATE_PATH else "default"

    doc = Document(path)
    found: set[str] = set()
    for p in _iter_all_paragraphs(doc):
        lower = p.text.lower()
        for field, aliases in PLACEHOLDER_ALIASES.items():
            if any(a.lower() in lower for a in aliases):
                found.add(field)

    page_breaks = _count_page_breaks(doc)
    return mode, sorted(found), page_breaks + 1


def _format_age_display(age: str) -> str:
    cleaned = age.strip()
    if cleaned.isdigit():
        return f"{cleaned} Years"
    return cleaned


def _format_gender_short(gender: str) -> str:
    g = (gender or "").strip().upper()
    if not g or g in {"-", "NA", "N/A", "NONE", "NULL", "?"}:
        return ""
    if g.startswith("F"):
        return "F"
    if g.startswith("M"):
        return "M"
    return gender.strip()


def _extract_numeric_age(age: str) -> float | None:
    s = (age or "").strip().lower()
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    if not m:
        return None
    val = float(m.group(1))
    if "month" in s or "mo" in s:
        return val / 12.0
    if "day" in s or "week" in s:
        return val / 365.0
    return val


def _format_patient_name_with_title(name: str, gender_short: str, age: str = "") -> str:
    """
    Uppercase patient name and prefix based on age and gender (unless already titled):
      - Male < 18: MAST.
      - Male >= 18 (or unknown age): MR.
      - Female < 18: MISS.
      - Female >= 18 (or unknown age): MS.
      - Gender-neutral / Other (any age): MX.
    """
    cleaned = " ".join(name.strip().split()).upper()
    if not cleaned:
        return cleaned
    if re.match(r"^(?:MR|MRS|MS|MISS|MAST|MASTER|MX|SMT|SHRI|DR)\.?\s+", cleaned):
        return cleaned

    if not gender_short:
        return cleaned

    age_num = _extract_numeric_age(age)
    is_minor = age_num is not None and age_num < 18

    if gender_short == "M":
        prefix = "MAST." if is_minor else "MR."
    elif gender_short == "F":
        prefix = "MISS." if is_minor else "MS."
    else:
        prefix = "MX."
    return f"{prefix} {cleaned}".strip()


def _format_blood_group_full(bg: str) -> str:
    """Format 'B+' -> 'B Rh Positive', 'A-' -> 'A Rh Negative', etc."""
    cleaned = (bg or "O+").strip().upper().replace(" ", "")
    if "RH" in cleaned:
        return bg.strip()
    if cleaned.endswith("+"):
        abo = cleaned[:-1]
        return f"{abo} Rh Positive"
    if cleaned.endswith("-"):
        abo = cleaned[:-1]
        return f"{abo} Rh Negative"
    return bg.strip() or "O Rh Positive"


def _build_field_mapping(patient: PatientRecord, index: int = 1) -> dict[str, str]:
    default_date = date.today().strftime("%d/%m/%Y")
    collection_date = patient.collection_date or default_date
    reporting_date = patient.report_date or collection_date
    sample_id = (patient.sample_id or "").strip() or "433"
    age_display = _format_age_display(patient.age)
    gender_short = _format_gender_short(patient.gender)
    age_gender = age_display
    blood_group_full = _format_blood_group_full(patient.blood_group)

    if patient.report_type == "glucose_fasting" and (patient.test_value or "").strip():
        test_title = "BLOOD GLUCOSE LEVEL ( FASTING )"
        test_description = "Glucose Fasting"
        test_value = (patient.test_value or "").strip()
        test_unit = "mg/dL"
        reference_range = "70 - 110"
    else:
        test_title = "BLOOD GROUP"
        test_description = "Blood Group :"
        test_value = blood_group_full
        test_unit = ""
        reference_range = ""

    return {
        "name": _format_patient_name_with_title(patient.name, gender_short, age_display),
        "age": age_display,
        "gender": gender_short,
        "age_gender": age_gender,
        "blood_group": blood_group_full,
        "referral_doctor": (patient.referral_doctor or "SELF").strip(),
        "patient_type": (patient.patient_type or "Direct").strip(),
        "sample_id": sample_id,
        "collection_date": collection_date,
        "reporting_date": reporting_date,
        "test_title": test_title,
        "test_description": test_description,
        "test_value": test_value,
        "test_unit": test_unit,
        "reference_range": reference_range,
        "note_body": CLINICAL_SIGNIFICANCE_TEXT,
    }


def _update_barcode_image_if_custom(doc: Document, sample_id: str) -> None:
    """If sample_id != '433', replace the barcode image blip inside the Pt.Type/ID cell."""
    if not sample_id or sample_id == "433":
        return
    barcode_bytes = _render_barcode_png(sample_id)
    for table in doc.tables:
        if len(table.rows) >= 3 and len(table.columns) >= 2:
            cell = table.cell(2, 0)
            if "Pt.Type" in cell.text:
                for p in cell.paragraphs:
                    for blip in p._p.xpath(".//a:blip"):
                        r_id = blip.get(qn("r:embed"))
                        if r_id and r_id in doc.part.related_parts:
                            doc.part.related_parts[r_id]._blob = barcode_bytes
                return


def _populate_document(doc: Document, patient: PatientRecord, index: int = 1) -> None:
    mapping = _build_field_mapping(patient, index=index)
    total_replaced = 0
    for p in _iter_all_paragraphs(doc):
        total_replaced += _replace_in_paragraph_runs(p, mapping)
    _update_barcode_image_if_custom(doc, mapping["sample_id"])
    if total_replaced == 0:
        _apply_label_fallback(doc, mapping)


def generate_single_docx_bytes(patient: PatientRecord, index: int = 1) -> bytes:
    template_path, _ = get_active_template_path()
    doc = Document(template_path)
    _trim_to_first_copy_if_multi(doc)
    _populate_document(doc, patient, index=index)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _populate_cloned_element(element, master_doc: Document, mapping: dict[str, str]) -> int:
    replaced = 0
    for p_el in element.xpath(".//w:p") if element.tag != qn("w:p") else [element]:
        replaced += _replace_in_paragraph_runs(Paragraph(p_el, master_doc), mapping)
    return replaced


def generate_combined_docx_bytes(patients: list[PatientRecord]) -> bytes:
    template_path, _ = get_active_template_path()
    master_doc = Document(template_path)
    _trim_to_first_copy_if_multi(master_doc)

    master_body = master_doc.element.body
    sect_pr = master_body.find(qn("w:sectPr"))

    template_elements = [copy.deepcopy(child) for child in list(master_body) if child.tag != qn("w:sectPr")]

    for child in list(master_body):
        if child.tag != qn("w:sectPr"):
            master_body.remove(child)

    barcode_cache: dict[str, str] = {}

    for idx, patient in enumerate(patients, start=1):
        mapping = _build_field_mapping(patient, index=idx)
        custom_barcode_r_id: str | None = None
        if mapping["sample_id"] != "433":
            if mapping["sample_id"] not in barcode_cache:
                barcode_bytes = _render_barcode_png(mapping["sample_id"])
                _, r_id = master_doc.part.get_or_add_image_part(io.BytesIO(barcode_bytes))
                barcode_cache[mapping["sample_id"]] = r_id
            custom_barcode_r_id = barcode_cache[mapping["sample_id"]]

        for tpl_el in template_elements:
            cloned = copy.deepcopy(tpl_el)
            _populate_cloned_element(cloned, master_doc, mapping)
            if custom_barcode_r_id and cloned.tag == qn("w:tbl"):
                text_dump = "".join(cloned.itertext())
                if "Pt.Type" in text_dump:
                    rows = cloned.findall(qn("w:tr"))
                    if len(rows) >= 3:
                        first_cell = rows[2].find(qn("w:tc"))
                        if first_cell is not None:
                            for blip in first_cell.xpath(".//a:blip"):
                                blip.set(qn("r:embed"), custom_barcode_r_id)

            if sect_pr is not None:
                sect_pr.addprevious(cloned)
            else:
                master_body.append(cloned)

        if idx < len(patients):
            br_p = OxmlElement("w:p")
            br_r = OxmlElement("w:r")
            br = OxmlElement("w:br")
            br.set(qn("w:type"), "page")
            br_r.append(br)
            br_p.append(br_r)
            if sect_pr is not None:
                sect_pr.addprevious(br_p)
            else:
                master_body.append(br_p)

    out = io.BytesIO()
    master_doc.save(out)
    return out.getvalue()


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name.strip()).strip("_")
    return cleaned or "patient"


def generate_zip_docx_bytes(patients: list[PatientRecord]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, patient in enumerate(patients, start=1):
            docx_bytes = generate_single_docx_bytes(patient, index=idx)
            suffix = patient.blood_group or patient.test_value or "report"
            filename = f"{idx:03d}_{_safe_filename(patient.name)}_{_safe_filename(suffix)}.docx"
            zf.writestr(filename, docx_bytes)
    return out.getvalue()


def save_custom_template(file_bytes: bytes) -> tuple[str, list[str], int]:
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    Document(io.BytesIO(file_bytes))
    CUSTOM_TEMPLATE_PATH.write_bytes(file_bytes)
    return inspect_template(CUSTOM_TEMPLATE_PATH)


def reset_to_default_template() -> tuple[str, list[str], int]:
    if CUSTOM_TEMPLATE_PATH.exists():
        CUSTOM_TEMPLATE_PATH.unlink()
    ensure_default_template()
    return inspect_template(DEFAULT_TEMPLATE_PATH)


def _find_column(headers: list[str], candidates: list[str]) -> str | None:
    normalized = {re.sub(r"[\s_\-]+", "", h.lower()): h for h in headers}
    for cand in candidates:
        key = re.sub(r"[\s_\-]+", "", cand.lower())
        if key in normalized:
            return normalized[key]
    return None


_MONTH_MAP = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def _extract_normalized_date(text: str) -> str | None:
    """Extract a date like '27/11/2026', '2026-11-27', or 'Locus-27th-Nov-2026' -> 'DD/MM/YYYY'."""
    if not text:
        return None
    s = text.strip()

    # DD/MM/YYYY or DD-MM-YYYY
    m = re.search(r"\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\b", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= d <= 31 and 1 <= mo <= 12:
            return f"{d:02d}/{mo:02d}/{y:04d}"

    # YYYY-MM-DD or YYYY/MM/DD
    m = re.search(r"\b(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})\b", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= d <= 31 and 1 <= mo <= 12:
            return f"{d:02d}/{mo:02d}/{y:04d}"

    # 27th-Nov-2026 / 27 Nov 2026 / Locus-27th-Nov-2026
    m = re.search(
        r"(\d{1,2})(?:st|nd|rd|th)?[\s\-_/]+([A-Za-z]{3,9})[\s\-_/]+(\d{4})",
        s,
        re.IGNORECASE,
    )
    if m:
        d = int(m.group(1))
        mo = _MONTH_MAP.get(m.group(2).lower())
        y = int(m.group(3))
        if mo and 1 <= d <= 31:
            return f"{d:02d}/{mo:02d}/{y:04d}"

    return None


def _normalize_gender_value(raw: str) -> str:
    g = (raw or "").strip()
    g_upper = g.upper()
    if not g_upper or g_upper in {"-", "NA", "N/A", "NONE", "NULL", "?"}:
        return ""
    if g_upper.startswith("F"):
        return "Female"
    if g_upper.startswith("M"):
        return "Male"
    return g


def _parse_gender_age(raw: str) -> tuple[str, str]:
    """Parse combined values like 'F13', 'M14', 'F/13', 'Female / 14', '14M' into (gender, age)."""
    cleaned = raw.strip()
    if not cleaned:
        return "", ""

    m = re.match(r"^\s*(female|male|other|f|m)\s*[/\-\s]*(\d+\s*(?:years?|yrs?)?)\s*$", cleaned, re.IGNORECASE)
    if m:
        g_raw, age_raw = m.group(1).upper(), m.group(2).strip()
        gender = "Female" if g_raw.startswith("F") else ("Male" if g_raw.startswith("M") else "Other")
        age = f"{age_raw} Years" if age_raw.isdigit() else age_raw
        return gender, age

    m_rev = re.match(r"^\s*(\d+)\s*[/\-\s]*(female|male|f|m)\s*$", cleaned, re.IGNORECASE)
    if m_rev:
        age_raw, g_raw = m_rev.group(1), m_rev.group(2).upper()
        gender = "Female" if g_raw.startswith("F") else "Male"
        return gender, f"{age_raw} Years"

    return "", _format_age_display(cleaned)


def parse_csv_bytes(raw_bytes: bytes) -> CsvParseResponse:
    text = None
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = raw_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("Unable to decode CSV file. Please upload a UTF-8 CSV.")

    all_rows = list(csv.reader(io.StringIO(text)))
    if not all_rows:
        raise ValueError("CSV file is empty or missing a header row.")

    name_cands = ["name", "patient_name", "patient name", "full_name", "fullname"]
    ga_cands = ["gender/age", "gender_age", "sex/age", "age/gender", "age_gender"]
    age_cands = ["age", "patient_age", "patient age", "years"]
    bg_cands = ["blood_group", "blood group", "bloodgroup", "blood_type", "blood type", "bg"]
    val_cands = ["value", "values", "test_value", "glucose", "glucose_fasting", "result"]

    header_idx = 0
    for idx, candidate_row in enumerate(all_rows[:20]):
        cand_headers = [c.strip() for c in candidate_row if c and c.strip()]
        if not cand_headers:
            continue
        has_name = _find_column(cand_headers, name_cands)
        has_age = _find_column(cand_headers, age_cands) or _find_column(cand_headers, ga_cands)
        has_res = _find_column(cand_headers, bg_cands) or _find_column(cand_headers, val_cands)
        if has_name and has_age and has_res:
            header_idx = idx
            break

    raw_header_row = [c.strip() for c in all_rows[header_idx]]
    headers = [h for h in raw_header_row if h]
    name_col = _find_column(headers, name_cands)
    gender_age_col = _find_column(headers, ga_cands)
    age_col = _find_column(headers, age_cands)
    gender_col = _find_column(headers, ["gender", "sex", "m/f", "mf", "f/m", "gender (m/f)", "sex (m/f)"])
    bg_col = _find_column(headers, bg_cands)
    val_col = _find_column(headers, val_cands)
    doctor_col = _find_column(headers, ["referral_doctor", "doctor", "ref_doctor"])
    sample_col = _find_column(headers, ["sample_id", "sample id", "patient_id"])
    coll_col = _find_column(headers, ["collection_date", "collection date"])
    date_col = _find_column(headers, ["reporting_date", "report_date", "date"])

    if not name_col or (not age_col and not gender_age_col) or (not bg_col and not val_col):
        missing = []
        if not name_col:
            missing.append("name")
        if not age_col and not gender_age_col:
            missing.append("age (or Gender/Age)")
        if not bg_col and not val_col:
            missing.append("blood_group (or value)")
        raise ValueError(
            f"CSV is missing required column(s): {', '.join(missing)}. Found columns: {', '.join(headers)}"
        )

    rows: list[CsvRowPreview] = []
    valid_count = 0
    invalid_count = 0
    detected_sheet_date: str | None = None

    # Check any banner rows above the header row for a sheet-level date (e.g. 'Locus 1st-Dec-2026')
    for pre_row in all_rows[:header_idx]:
        for cell_val in pre_row:
            parsed_d = _extract_normalized_date(cell_val)
            if parsed_d:
                detected_sheet_date = parsed_d
                break
        if detected_sheet_date:
            break

    known_data_cols = {
        c for c in (name_col, gender_age_col, age_col, gender_col, bg_col, val_col, doctor_col, sample_col) if c
    }

    for data_row in all_rows[header_idx + 1 :]:
        cleaned_row: dict[str, str] = {}
        extra_values: list[str] = []
        for col_idx, cell_val in enumerate(data_row):
            val_str = cell_val.strip() if cell_val else ""
            key_str = raw_header_row[col_idx] if col_idx < len(raw_header_row) else ""
            if key_str:
                cleaned_row[key_str] = val_str
                if key_str not in known_data_cols and val_str:
                    extra_values.append(val_str)
            elif val_str:
                extra_values.append(val_str)

        if not detected_sheet_date:
            for extra in extra_values:
                parsed_d = _extract_normalized_date(extra)
                if parsed_d:
                    detected_sheet_date = parsed_d
                    break

        raw_name = " ".join(cleaned_row.get(name_col, "").split()).upper()
        raw_ga = cleaned_row.get(gender_age_col, "") if gender_age_col else ""
        raw_age = cleaned_row.get(age_col, "") if age_col else ""
        raw_gender = cleaned_row.get(gender_col, "") if gender_col else ""
        raw_bg = cleaned_row.get(bg_col, "") if bg_col else ""
        raw_val = cleaned_row.get(val_col, "") if val_col else ""

        # Skip trailing or blank separator rows that have no patient data
        if not raw_name and not raw_ga and not raw_age and not raw_bg and not raw_val:
            continue

        row_idx = len(rows) + 1

        normalized_gender = _normalize_gender_value(raw_gender)
        if raw_ga and not raw_age:
            parsed_gender, parsed_age = _parse_gender_age(raw_ga)
            raw_gender = normalized_gender or parsed_gender
            raw_age = parsed_age
        else:
            raw_age = _format_age_display(raw_age) if raw_age else ""
            raw_gender = normalized_gender

        raw_doc = cleaned_row.get(doctor_col, "SELF") if doctor_col else "SELF"
        raw_sample = cleaned_row.get(sample_col, "") if sample_col else None
        raw_coll_raw = cleaned_row.get(coll_col, "") if coll_col else ""
        raw_date_raw = cleaned_row.get(date_col, "") if date_col else ""
        raw_coll = (_extract_normalized_date(raw_coll_raw) or raw_coll_raw) if raw_coll_raw else None
        raw_date = (_extract_normalized_date(raw_date_raw) or raw_date_raw) if raw_date_raw else None
        if not raw_coll and raw_date:
            raw_coll = raw_date
        if not raw_date and raw_coll:
            raw_date = raw_coll
        if not detected_sheet_date and (raw_coll or raw_date):
            detected_sheet_date = raw_coll or raw_date

        is_blood_group = bool(bg_col and (raw_bg or not raw_val))
        report_type = "blood_group" if is_blood_group else "glucose_fasting"

        errors = []
        if not raw_name:
            errors.append("Missing name")
        if not raw_age:
            errors.append("Missing age")
        if is_blood_group and not raw_bg:
            errors.append("Missing blood group")
        if not is_blood_group and not raw_val:
            errors.append("Missing test value")

        norm_bg = normalize_blood_group(raw_bg) if raw_bg else ""
        if errors:
            invalid_count += 1
            rows.append(
                CsvRowPreview(
                    row_number=row_idx,
                    name=raw_name,
                    age=raw_age,
                    gender=raw_gender,
                    blood_group=norm_bg,
                    report_type=report_type,
                    test_value=raw_val or None,
                    referral_doctor=raw_doc or "SELF",
                    sample_id=raw_sample or None,
                    collection_date=raw_coll or None,
                    report_date=raw_date or None,
                    valid=False,
                    error="; ".join(errors),
                )
            )
        else:
            valid_count += 1
            rows.append(
                CsvRowPreview(
                    row_number=row_idx,
                    name=raw_name,
                    age=raw_age,
                    gender=raw_gender,
                    blood_group=norm_bg,
                    report_type=report_type,
                    test_value=raw_val or None,
                    referral_doctor=raw_doc or "SELF",
                    sample_id=raw_sample or None,
                    collection_date=raw_coll or None,
                    report_date=raw_date or None,
                    valid=True,
                    error=None,
                )
            )

    return CsvParseResponse(
        total_rows=len(rows),
        valid_count=valid_count,
        invalid_count=invalid_count,
        detected_columns=headers,
        detected_date=detected_sheet_date,
        rows=rows,
    )
