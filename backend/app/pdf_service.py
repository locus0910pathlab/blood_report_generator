from __future__ import annotations

import io
import zipfile
from functools import lru_cache

import fitz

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


@lru_cache(maxsize=8)
def _load_asset_bytes(path_str: str) -> bytes:
    with open(path_str, "rb") as f:
        return f.read()


def _draw_centered_text(page: fitz.Page, y: float, text: str, fontname: str, fontsize: float, x0: float = 39.25, x1: float = 565.75) -> None:
    w = fitz.get_text_length(text, fontname=fontname, fontsize=fontsize)
    x = x0 + max(0.0, (x1 - x0 - w) / 2.0)
    page.insert_text((x, y), text, fontname=fontname, fontsize=fontsize, color=(0, 0, 0))


def _render_patient_page(doc: fitz.Document, patient: PatientRecord, index: int, img_xrefs: dict[str, int]) -> None:
    page = doc.new_page(width=PAGE_W, height=PAGE_H)
    mapping = _build_field_mapping(patient, index=index)

    def place_image(key: str, rect: fitz.Rect, img_bytes: bytes) -> None:
        if key in img_xrefs:
            page.insert_image(rect, xref=img_xrefs[key])
        else:
            xref = page.insert_image(rect, stream=img_bytes)
            img_xrefs[key] = xref

    # 1. Background faint watermark (opaque RGB to match docx soft fill, placed below METHOD line)
    wm_path = WATERMARK_RGB_ASSET if WATERMARK_RGB_ASSET.exists() else WATERMARK_ASSET
    if wm_path.exists():
        place_image("watermark", fitz.Rect(104.9, 388.0, 490.1, 511.4), _load_asset_bytes(str(wm_path)))

    # 2. Top-left LOCUS PATHOLOGY LAB logo
    if LOGO_ASSET.exists():
        place_image("logo", fitz.Rect(18.0, 12.0, 212.0, 92.0), _load_asset_bytes(str(LOGO_ASSET)))

    # 3. Patient Info Block (Times-Bold labels, Times-Roman values)
    y_r0 = 149.0
    y_r1 = 167.0
    y_r2 = 183.5

    # Left column
    lbl_name = "Patient Name : "
    page.insert_text((41.3, y_r0), lbl_name, fontname="tibo", fontsize=10, color=(0, 0, 0))
    w_ln = fitz.get_text_length(lbl_name, fontname="tibo", fontsize=10)
    page.insert_text((41.3 + w_ln, y_r0), mapping["name"], fontname="tiro", fontsize=10, color=(0, 0, 0))

    lbl_doc = "Referral Doctor: "
    page.insert_text((41.3, y_r1), lbl_doc, fontname="tibo", fontsize=10, color=(0, 0, 0))
    w_ld = fitz.get_text_length(lbl_doc, fontname="tibo", fontsize=10)
    page.insert_text((41.3 + w_ld, y_r1), mapping["referral_doctor"], fontname="tiro", fontsize=10, color=(0, 0, 0))

    lbl_pt = "Pt.Type / ID : "
    page.insert_text((41.3, y_r2), lbl_pt, fontname="tibo", fontsize=10, color=(0, 0, 0))
    w_lp = fitz.get_text_length(lbl_pt, fontname="tibo", fontsize=10)
    pt_val = f"{mapping['patient_type']}/ "
    page.insert_text((41.3 + w_lp, y_r2), pt_val, fontname="tiro", fontsize=10, color=(0, 0, 0))
    w_ptv = fitz.get_text_length(pt_val, fontname="tiro", fontsize=10)

    sample_id = mapping["sample_id"]
    bc_x0 = 41.3 + w_lp + w_ptv + 1.5
    bc_rect = fitz.Rect(bc_x0, y_r2 - 11.5, bc_x0 + 62.0, y_r2 + 1.5)
    if sample_id == "433" and BARCODE_DIRECT_ASSET.exists():
        place_image("barcode_433", bc_rect, _load_asset_bytes(str(BARCODE_DIRECT_ASSET)))
    else:
        place_image(f"barcode_{sample_id}", bc_rect, _render_barcode_png(sample_id))

    # Right column (aligned to right side with vertically aligned ':')
    rx_lbl = 398.0
    rx_col = 478.0
    page.insert_text((rx_lbl, y_r0), "Age / Gender", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((rx_col, y_r0), ": ", fontname="tibo", fontsize=10, color=(0, 0, 0))
    w_colon = fitz.get_text_length(": ", fontname="tibo", fontsize=10)
    page.insert_text((rx_col + w_colon, y_r0), mapping["age_gender"], fontname="tiro", fontsize=10, color=(0, 0, 0))

    page.insert_text((rx_lbl, y_r1), "Collection Date", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((rx_col, y_r1), ": ", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((rx_col + w_colon, y_r1), mapping["collection_date"], fontname="tiro", fontsize=10, color=(0, 0, 0))

    # 4. Horizontal lines & BLOOD GROUP title
    page.draw_line((39.25, 210.1), (565.75, 210.1), color=(0, 0, 0), width=1.0)
    _draw_centered_text(page, 223.8, mapping["test_title"], fontname="tibo", fontsize=10)
    page.draw_line((39.25, 229.5), (565.75, 229.5), color=(0, 0, 0), width=1.0)

    # 5. 4-Column Results Table Headers
    y_th = 243.5
    page.insert_text((41.3, y_th), "Test Description", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((251.8, y_th), "Value(s)", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((351.9, y_th), "Unit", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((409.9, y_th), "Reference Range", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.draw_line((39.25, 249.2), (565.75, 249.2), color=(0, 0, 0), width=1.0)

    # 6. Results Data Row
    y_td = 262.8
    page.insert_text((41.3, y_td), mapping["test_description"], fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((251.8, y_td), mapping["test_value"], fontname="tiro", fontsize=10, color=(0, 0, 0))
    if mapping["test_unit"]:
        page.insert_text((351.9, y_td), mapping["test_unit"], fontname="tiro", fontsize=10, color=(0, 0, 0))
    if mapping["reference_range"]:
        page.insert_text((409.9, y_td), mapping["reference_range"], fontname="tiro", fontsize=10, color=(0, 0, 0))

    # 7. Clinical Significance
    page.insert_text((41.3, 283.0), "Clinical Significance:", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_textbox(
        fitz.Rect(41.3, 287.0, 563.0, 340.0),
        CLINICAL_SIGNIFICANCE_TEXT,
        fontname="helv",
        fontsize=10,
        lineheight=1.18,
        color=(0, 0, 0),
    )

    # 8. METHOD + bottom rule (with clean gap above rule)
    page.insert_text((41.3, 350.5), "METHOD :", fontname="tibo", fontsize=10, color=(0, 0, 0))
    page.insert_text((41.3, 363.0), METHOD_TEXT, fontname="helv", fontsize=10, color=(0, 0, 0))
    page.draw_line((39.25, 376.5), (565.75, 376.5), color=(0, 0, 0), width=1.0)

    # 9. **END OF REPORT**
    _draw_centered_text(page, 398.0, "**END OF REPORT**", fontname="tiro", fontsize=10)

    # 10. Checked By | Authenticity Check QR | Consultant Pathologist signature
    page.insert_text((79.3, 466.0), "Checked By", fontname="tibo", fontsize=10, color=(0, 0, 0))

    if QR_ASSET.exists():
        place_image("qr", fitz.Rect(220.45, 419.5, 252.9, 452.0), _load_asset_bytes(str(QR_ASSET)))
    page.insert_text((201.6, 467.5), "Authenticity Check", fontname="tiro", fontsize=9, color=(0, 0, 0))

    if SIGNATURE_ONLY_ASSET.exists():
        place_image("sig", fitz.Rect(459.85, 433.5, 535.6, 456.3), _load_asset_bytes(str(SIGNATURE_ONLY_ASSET)))

    for txt, fn, sz, y_pos in [
        ("Consultant Pathologist", "tiro", 9, 463.5),
        ("Dr. Rajashree", "tibo", 10, 474.0),
        ("Deshmukh(Dhavale)", "tibo", 10, 485.0),
        ("MBBS MD ( Pathology)", "tiro", 9, 501.5),
        ("Reg No. 2003010243", "tiro", 9, 517.0),
    ]:
        _draw_centered_text(page, y_pos, txt, fontname=fn, fontsize=sz, x0=445.0, x1=556.0)

    # 11. Full-bleed Footer Banner
    if FOOTER_ASSET.exists():
        place_image("footer", fitz.Rect(0.0, 755.0, PAGE_W, PAGE_H), _load_asset_bytes(str(FOOTER_ASSET)))


def generate_single_pdf_bytes(patient: PatientRecord, index: int = 1) -> bytes:
    doc = fitz.open()
    _render_patient_page(doc, patient, index=index, img_xrefs={})
    return doc.tobytes(garbage=3, deflate=True)


def generate_combined_pdf_bytes(patients: list[PatientRecord]) -> bytes:
    doc = fitz.open()
    img_xrefs: dict[str, int] = {}
    for idx, patient in enumerate(patients, start=1):
        _render_patient_page(doc, patient, index=idx, img_xrefs=img_xrefs)
    return doc.tobytes(garbage=3, deflate=True)


def generate_zip_pdf_bytes(patients: list[PatientRecord]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, patient in enumerate(patients, start=1):
            pdf_bytes = generate_single_pdf_bytes(patient, index=idx)
            suffix = patient.blood_group or patient.test_value or "report"
            filename = f"{idx:03d}_{_safe_filename(patient.name)}_{_safe_filename(suffix)}.pdf"
            zf.writestr(filename, pdf_bytes)
    return out.getvalue()
