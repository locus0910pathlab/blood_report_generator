# Locus Pathology Lab — Blood Group Report Generator

A Python (FastAPI + `python-docx` + PyMuPDF) and React (Vite + `docx-preview`) web application to generate, preview, and download **Locus Pathology Lab** Blood Group reports in both **Word (`.docx`)** and **PDF (`.pdf`)** formats, for individual patients or batches uploaded via CSV.

## Features

- **Exact Locus Pathology Lab Layout**: Matches the official Locus Pathology Lab letterhead, centered watermark, patient details block (`MISS.` / `MR.` title prefixing, `Age / Gender`, `Collection Date`, barcode), `BLOOD GROUP` table (`B Rh Positive`, `O Rh Positive`, etc.), Clinical Significance, Method, Authenticity Check QR, Pathologist signature, and footer banner.
- **Live `.docx` Preview & Dual Export**: Preview the generated Word report right in the browser before downloading in **`.docx`** or **`.pdf`**.
- **CSV Batch Engine**:
  - Supports `Name`, `Gender/Age` (e.g., `F13`, `M14`) or separate `Age`/`Gender`, and `Blood Group` columns.
  - Automatically converts patient names to **ALL CAPS** with gender-based `MISS.` / `MR.` titles.
  - Automatically detects report dates from date columns or sheet metadata (e.g., `Locus-27th-Nov-2026` → `27/11/2026`), with manual override.
  - Exports all reports as **Combined `.docx`**, **Combined `.pdf`**, **ZIP of `.docx`**, or **ZIP of `.pdf`**.
- **Custom `.docx` Template Manager**: Upload your own `.docx` template or reset to the built-in Locus Pathology Lab template anytime.

## Running Locally

### 1. Python Backend (`http://127.0.0.1:8000`)

```bash
cd backend
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/uvicorn app.main:app --reload --port 8000
```

### 2. React Frontend (`http://localhost:5173`)

```bash
cd frontend
npm install
npm run dev
```
