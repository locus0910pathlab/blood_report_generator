from __future__ import annotations

import io
import re
from contextlib import asynccontextmanager
from datetime import date

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response

from .docx_service import (
    ensure_default_template,
    generate_combined_docx_bytes,
    generate_single_docx_bytes,
    generate_zip_docx_bytes,
    get_active_template_path,
    inspect_template,
    parse_csv_bytes,
    reset_to_default_template,
    save_custom_template,
)
from .models import (
    BatchGenerateRequest,
    CsvParseResponse,
    PatientRecord,
    TemplateInfoResponse,
)
from .pdf_service import (
    generate_combined_pdf_bytes,
    generate_single_pdf_bytes,
    generate_zip_pdf_bytes,
)

DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
PDF_MEDIA_TYPE = "application/pdf"
ZIP_MEDIA_TYPE = "application/zip"


@asynccontextmanager
async def lifespan(_app: FastAPI):
    ensure_default_template()
    yield


app = FastAPI(
    title="Blood Group Word Report Generator API",
    version="1.0.0",
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
        "http://localhost:3000",
        "https://bloodreportgeneratorlocus.vercel.app",
    ],
    allow_origin_regex=r"https://.*\.vercel\.app",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _safe_download_name(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name.strip()).strip("_")
    return cleaned or "patient"


@app.get("/api/health")
def health_check():
    return {"status": "ok"}


@app.get("/api/template", response_model=TemplateInfoResponse)
def get_template_info():
    path, _ = get_active_template_path()
    mode, placeholders, page_count = inspect_template(path)
    return TemplateInfoResponse(
        mode=mode,
        filename=path.name,
        placeholders_found=placeholders,
        page_count_in_source=page_count,
    )


@app.post("/api/template/upload", response_model=TemplateInfoResponse)
async def upload_template(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Please upload a valid .docx Word file.")

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="Uploaded .docx file is empty.")

    try:
        mode, placeholders, page_count = save_custom_template(content)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Invalid .docx file: {exc}") from exc

    path, _ = get_active_template_path()
    return TemplateInfoResponse(
        mode=mode,
        filename=file.filename or path.name,
        placeholders_found=placeholders,
        page_count_in_source=page_count,
    )


@app.post("/api/template/reset", response_model=TemplateInfoResponse)
def reset_template():
    mode, placeholders, page_count = reset_to_default_template()
    path, _ = get_active_template_path()
    return TemplateInfoResponse(
        mode=mode,
        filename=path.name,
        placeholders_found=placeholders,
        page_count_in_source=page_count,
    )


@app.get("/api/template/download")
def download_active_template():
    path, _ = get_active_template_path()
    return Response(
        content=path.read_bytes(),
        media_type=DOCX_MEDIA_TYPE,
        headers={"Content-Disposition": f'attachment; filename="{path.name}"'},
    )


@app.post("/api/generate/single")
def generate_single_report(patient: PatientRecord):
    try:
        docx_bytes = generate_single_docx_bytes(patient)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to generate report: {exc}") from exc

    filename = f"Blood_Group_Report_{_safe_download_name(patient.name)}.docx"
    return Response(
        content=docx_bytes,
        media_type=DOCX_MEDIA_TYPE,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Suggested-Filename": filename,
        },
    )


@app.post("/api/generate/single/pdf")
def generate_single_pdf_report(patient: PatientRecord):
    try:
        pdf_bytes = generate_single_pdf_bytes(patient)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to generate PDF report: {exc}") from exc

    filename = f"Blood_Group_Report_{_safe_download_name(patient.name)}.pdf"
    return Response(
        content=pdf_bytes,
        media_type=PDF_MEDIA_TYPE,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Suggested-Filename": filename,
        },
    )


@app.post("/api/csv/parse", response_model=CsvParseResponse)
async def parse_csv_upload(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".csv"):
        raise HTTPException(status_code=400, detail="Please upload a .csv file.")

    raw = await file.read()
    if not raw:
        raise HTTPException(status_code=400, detail="Uploaded CSV file is empty.")

    try:
        return parse_csv_bytes(raw)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/csv/template")
def download_csv_template():
    today_banner = date.today().strftime("Locus-%d-%b-%Y")
    template = (
        f"{today_banner} ,,,,,\n"
        ",,,,,\n"
        "No.,Name,Age,Phone No.,M/F,Blood Group\n"
    )
    return Response(
        content=template.encode("utf-8"),
        media_type="text/csv",
        headers={"Content-Disposition": 'attachment; filename="locus_patient_template.csv"'},
    )


@app.get("/api/csv/sample")
def download_sample_csv():
    today_banner = date.today().strftime("Locus-%d-%b-%Y")
    sample = (
        f"{today_banner} ,,,,,\n"
        ",,,,,\n"
        "No.,Name,Age,Phone No.,M/F,Blood Group\n"
        "1,SAHIBA ANSARI,13,8261855809,F,B+\n"
        "2,ISHITA CHAVHAN,14,9307727871,F,O+\n"
        "3,ROHAN DESHMUKH,14,9822130577,M,A+\n"
        "4,NISHA GANGANE,13,7666226284,F,AB+\n"
    )
    return Response(
        content=sample.encode("utf-8"),
        media_type="text/csv",
        headers={"Content-Disposition": 'attachment; filename="sample_patients.csv"'},
    )


@app.post("/api/generate/batch")
def generate_batch_reports(payload: BatchGenerateRequest):
    try:
        patients = payload.patients
        if payload.shared_date and payload.shared_date.strip():
            shared = payload.shared_date.strip()
            patients = [
                p.model_copy(
                    update={
                        "collection_date": p.collection_date or shared,
                        "report_date": p.report_date or shared,
                    }
                )
                for p in patients
            ]

        if payload.output_format == "zip_docx":
            zip_bytes = generate_zip_docx_bytes(patients)
            return Response(
                content=zip_bytes,
                media_type=ZIP_MEDIA_TYPE,
                headers={
                    "Content-Disposition": 'attachment; filename="blood_group_reports.zip"',
                    "X-Suggested-Filename": "blood_group_reports.zip",
                },
            )
        if payload.output_format == "combined_pdf":
            pdf_bytes = generate_combined_pdf_bytes(patients)
            return Response(
                content=pdf_bytes,
                media_type=PDF_MEDIA_TYPE,
                headers={
                    "Content-Disposition": 'attachment; filename="blood_group_reports_combined.pdf"',
                    "X-Suggested-Filename": "blood_group_reports_combined.pdf",
                },
            )
        if payload.output_format == "zip_pdf":
            zip_bytes = generate_zip_pdf_bytes(patients)
            return Response(
                content=zip_bytes,
                media_type=ZIP_MEDIA_TYPE,
                headers={
                    "Content-Disposition": 'attachment; filename="blood_group_reports_pdf.zip"',
                    "X-Suggested-Filename": "blood_group_reports_pdf.zip",
                },
            )
        combined_bytes = generate_combined_docx_bytes(patients)
        return Response(
            content=combined_bytes,
            media_type=DOCX_MEDIA_TYPE,
            headers={
                "Content-Disposition": 'attachment; filename="blood_group_reports_combined.docx"',
                "X-Suggested-Filename": "blood_group_reports_combined.docx",
            },
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to generate batch reports: {exc}") from exc
