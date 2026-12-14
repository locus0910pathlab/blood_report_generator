from __future__ import annotations

import io
import zipfile
from functools import lru_cache

from reportlab.lib.colors import black
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph

from .docx_service import (
    ASSETS_DIR,
    BARCODE_DIRECT_ASSET,
    CLINICAL_SIGNIFICANCE_TEXT,
    FOOTER_ASSET,
    LOGO_ASSET,
    METHOD_TEXT,
    QR_ASSET,
    SIGNATURE_ONLY_ASSET,
    WATERMARK_ASSET,
    _build_field_mapping,
    _render_barcode_png,
    _safe_filename,
)
from .models import PatientRecord

PAGE_W = 594.96
PAGE_H = 842.04
WATERMARK_RGB_ASSET = ASSETS_DIR / "locus_watermark_rgb.png"

_CLINICAL_STYLE = ParagraphStyle(
    "ClinicalSignificance",
    fontName="Helvetica",
    fontSize=10,
    leading=11.8,
    textColor=black,
)


@lru_cache(maxsize=12)
def _load_asset_reader(path_str: str) -> ImageReader:
    with open(path_str, "rb") as f:
        return ImageReader(io.BytesIO(f.read()))


def _y(top_y: float) -> float:
    """Convert top-down coordinate to ReportLab bottom-up y."""
    return PAGE_H - top_y


def _draw_rect_image(c: canvas.Canvas, img: ImageReader, x0: float, y0: float, x1: float, y1: float, mask=None) -> None:
    c.drawImage(img, x0, PAGE_H - y1, width=(x1 - x0), height=(y1 - y0), mask=mask)


def _draw_centered_text(c: canvas.Canvas, y_top: float, text: str, fontname: str, fontsize: float, x0: float = 39.25, x1: float = 565.75) -> None:
    c.setFont(fontname, fontsize)
    c.drawCentredString((x0 + x1) / 2.0, _y(y_top), text)


def _render_patient_page(c: canvas.Canvas, patient: PatientRecord, index: int, dynamic_barcodes: dict[str, ImageReader]) -> None:
    mapping = _build_field_mapping(patient, index=index)
    c.setFillColor(black)
    c.setStrokeColor(black)

    # 1. Background faint watermark (opaque RGB below METHOD line)
    wm_path = WATERMARK_RGB_ASSET if WATERMARK_RGB_ASSET.exists() else WATERMARK_ASSET
    if wm_path.exists():
        _draw_rect_image(c, _load_asset_reader(str(wm_path)), 104.9, 388.0, 490.1, 511.4, mask=None)

    # 2. Top-left LOCUS PATHOLOGY LAB logo
    if LOGO_ASSET.exists():
        _draw_rect_image(c, _load_asset_reader(str(LOGO_ASSET)), 18.0, 12.0, 212.0, 92.0, mask="auto")

    # 3. Patient Info Block (Times-Bold labels, Times-Roman values)
    y_r0 = 149.0
    y_r1 = 167.0
    y_r2 = 183.5

    # Left column
    lbl_name = "Patient Name : "
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(y_r0), lbl_name)
    w_ln = stringWidth(lbl_name, "Times-Bold", 10)
    c.setFont("Times-Roman", 10)
    c.drawString(41.3 + w_ln, _y(y_r0), mapping["name"])

    lbl_doc = "Referral Doctor: "
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(y_r1), lbl_doc)
    w_ld = stringWidth(lbl_doc, "Times-Bold", 10)
    c.setFont("Times-Roman", 10)
    c.drawString(41.3 + w_ld, _y(y_r1), mapping["referral_doctor"])

    lbl_pt = "Pt.Type / ID : "
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(y_r2), lbl_pt)
    w_lp = stringWidth(lbl_pt, "Times-Bold", 10)
    pt_val = f"{mapping['patient_type']}/ "
    c.setFont("Times-Roman", 10)
    c.drawString(41.3 + w_lp, _y(y_r2), pt_val)
    w_ptv = stringWidth(pt_val, "Times-Roman", 10)

    sample_id = mapping["sample_id"]
    bc_x0 = 41.3 + w_lp + w_ptv + 1.5
    if sample_id == "433" and BARCODE_DIRECT_ASSET.exists():
        bc_reader = _load_asset_reader(str(BARCODE_DIRECT_ASSET))
    else:
        if sample_id not in dynamic_barcodes:
            dynamic_barcodes[sample_id] = ImageReader(io.BytesIO(_render_barcode_png(sample_id)))
        bc_reader = dynamic_barcodes[sample_id]
    _draw_rect_image(c, bc_reader, bc_x0, y_r2 - 11.5, bc_x0 + 62.0, y_r2 + 1.5, mask="auto")

    # Right column (aligned to right side with vertically aligned ':')
    rx_lbl = 398.0
    rx_col = 478.0
    w_colon = stringWidth(": ", "Times-Bold", 10)

    c.setFont("Times-Bold", 10)
    c.drawString(rx_lbl, _y(y_r0), "Age / Gender")
    c.drawString(rx_col, _y(y_r0), ": ")
    c.setFont("Times-Roman", 10)
    c.drawString(rx_col + w_colon, _y(y_r0), mapping["age_gender"])

    c.setFont("Times-Bold", 10)
    c.drawString(rx_lbl, _y(y_r1), "Collection Date")
    c.drawString(rx_col, _y(y_r1), ": ")
    c.setFont("Times-Roman", 10)
    c.drawString(rx_col + w_colon, _y(y_r1), mapping["collection_date"])

    # 4. Horizontal lines & BLOOD GROUP title
    c.setLineWidth(1.0)
    c.line(39.25, _y(210.1), 565.75, _y(210.1))
    _draw_centered_text(c, 223.8, mapping["test_title"], fontname="Times-Bold", fontsize=10)
    c.line(39.25, _y(229.5), 565.75, _y(229.5))

    # 5. 4-Column Results Table Headers
    y_th = 243.5
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(y_th), "Test Description")
    c.drawString(251.8, _y(y_th), "Value(s)")
    c.drawString(351.9, _y(y_th), "Unit")
    c.drawString(409.9, _y(y_th), "Reference Range")
    c.line(39.25, _y(249.2), 565.75, _y(249.2))

    # 6. Results Data Row
    y_td = 262.8
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(y_td), mapping["test_description"])
    c.setFont("Times-Roman", 10)
    c.drawString(251.8, _y(y_td), mapping["test_value"])
    if mapping["test_unit"]:
        c.drawString(351.9, _y(y_td), mapping["test_unit"])
    if mapping["reference_range"]:
        c.drawString(409.9, _y(y_td), mapping["reference_range"])

    # 7. Clinical Significance
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(283.0), "Clinical Significance:")
    cs_para = Paragraph(CLINICAL_SIGNIFICANCE_TEXT, _CLINICAL_STYLE)
    _, cs_h = cs_para.wrapOn(c, 521.7, 100.0)
    cs_para.drawOn(c, 41.3, _y(287.0) - cs_h)

    # 8. METHOD + bottom rule
    c.setFont("Times-Bold", 10)
    c.drawString(41.3, _y(350.5), "METHOD :")
    c.setFont("Helvetica", 10)
    c.drawString(41.3, _y(363.0), METHOD_TEXT)
    c.line(39.25, _y(376.5), 565.75, _y(376.5))

    # 9. **END OF REPORT**
    _draw_centered_text(c, 398.0, "**END OF REPORT**", fontname="Times-Roman", fontsize=10)

    # 10. Checked By | Authenticity Check QR | Consultant Pathologist signature
    c.setFont("Times-Bold", 10)
    c.drawString(79.3, _y(466.0), "Checked By")

    if QR_ASSET.exists():
        _draw_rect_image(c, _load_asset_reader(str(QR_ASSET)), 220.45, 419.5, 252.9, 452.0, mask="auto")
    c.setFont("Times-Roman", 9)
    c.drawString(201.6, _y(467.5), "Authenticity Check")

    if SIGNATURE_ONLY_ASSET.exists():
        _draw_rect_image(c, _load_asset_reader(str(SIGNATURE_ONLY_ASSET)), 459.85, 433.5, 535.6, 456.3, mask="auto")

    for txt, fn, sz, y_pos in [
        ("Consultant Pathologist", "Times-Roman", 9, 463.5),
        ("Dr. Rajashree", "Times-Bold", 10, 474.0),
        ("Deshmukh(Dhavale)", "Times-Bold", 10, 485.0),
        ("MBBS MD ( Pathology)", "Times-Roman", 9, 501.5),
        ("Reg No. 2003010243", "Times-Roman", 9, 517.0),
    ]:
        _draw_centered_text(c, y_pos, txt, fontname=fn, fontsize=sz, x0=445.0, x1=556.0)

    # 11. Full-bleed Footer Banner
    if FOOTER_ASSET.exists():
        _draw_rect_image(c, _load_asset_reader(str(FOOTER_ASSET)), 0.0, 755.0, PAGE_W, PAGE_H, mask=None)


def generate_single_pdf_bytes(patient: PatientRecord, index: int = 1) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(PAGE_W, PAGE_H), pageCompression=1)
    _render_patient_page(c, patient, index=index, dynamic_barcodes={})
    c.showPage()
    c.save()
    return buf.getvalue()


def generate_combined_pdf_bytes(patients: list[PatientRecord]) -> bytes:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(PAGE_W, PAGE_H), pageCompression=1)
    dynamic_barcodes: dict[str, ImageReader] = {}
    for idx, patient in enumerate(patients, start=1):
        _render_patient_page(c, patient, index=idx, dynamic_barcodes=dynamic_barcodes)
        c.showPage()
    c.save()
    return buf.getvalue()


def generate_zip_pdf_bytes(patients: list[PatientRecord]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, patient in enumerate(patients, start=1):
            pdf_bytes = generate_single_pdf_bytes(patient, index=idx)
            suffix = patient.blood_group or patient.test_value or "report"
            filename = f"{idx:03d}_{_safe_filename(patient.name)}_{_safe_filename(suffix)}.pdf"
            zf.writestr(filename, pdf_bytes)
    return out.getvalue()
