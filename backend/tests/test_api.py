import io
import zipfile
from docx import Document
from fastapi.testclient import TestClient
from pypdf import PdfReader

from app.main import app


def _read_pdf_pages(pdf_bytes: bytes) -> list[str]:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    return [page.extract_text() or "" for page in reader.pages]


client = TestClient(app)


def _extract_doc_text(docx_bytes: bytes) -> str:
    doc = Document(io.BytesIO(docx_bytes))
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def test_health_and_default_template():
    res = client.get("/api/health")
    assert res.status_code == 200
    assert res.json() == {"status": "ok"}

    tpl = client.get("/api/template")
    assert tpl.status_code == 200
    data = tpl.json()
    assert data["mode"] == "default"
    assert set(["name", "age", "test_title", "test_value"]).issubset(
        set(data["placeholders_found"])
    )


def test_generate_exact_locus_blood_group():
    bg_res = client.post(
        "/api/generate/single",
        json={
            "name": "SAHIBA ANSARI",
            "age": "13 Years",
            "gender": "Female",
            "blood_group": "B+",
            "report_type": "blood_group",
            "collection_date": "27/11/2026",
        },
    )
    assert bg_res.status_code == 200
    bg_text = _extract_doc_text(bg_res.content)
    assert "MISS. SAHIBA ANSARI" in bg_text
    assert "13 Years" in bg_text
    assert "13 Years / F" not in bg_text
    assert "Age / Gender" not in bg_text
    assert "27/11/2026" in bg_text
    assert "BLOOD GROUP" in bg_text
    assert "Blood Group :" in bg_text
    assert "B Rh Positive" in bg_text
    assert "Clinical Significance:" in bg_text
    assert "METHOD :" in bg_text
    assert "**END OF REPORT**" in bg_text
    assert "Checked By" in bg_text
    assert "Authenticity Check" in bg_text
    assert "Dr. Rajashree" in bg_text
    assert "Reg No. 2003010243" in bg_text
    assert "{{" not in bg_text

    neg_res = client.post(
        "/api/generate/single",
        json={
            "name": "Ananya Verma",
            "age": "29",
            "gender": "Female",
            "blood_group": "a negative",
            "report_type": "blood_group",
        },
    )
    assert neg_res.status_code == 200
    neg_text = _extract_doc_text(neg_res.content)
    assert "29 Years" in neg_text
    assert "29 Years / F" not in neg_text
    assert "A Rh Negative" in neg_text


def test_csv_parse_and_batch_outputs():
    csv_data = (
        "No,Name,Gender/Age,Class,Phone,Blood Group,,2,,\n"
        "1,sahiba  ansari,F13,8th,8261855809,B+,,,,\n"
        "2,rohan deshmukh,M14,8th,9822130577,a+,,Locus-27th-Nov-2026,,\n"
        "3,,F14,8th,9999999999,O+,,,,\n"
        ",,,, ,,,,,\n"
    )
    parse_res = client.post(
        "/api/csv/parse",
        files={"file": ("patients.csv", csv_data.encode("utf-8"), "text/csv")},
    )
    assert parse_res.status_code == 200
    parsed = parse_res.json()
    assert parsed["total_rows"] == 3
    assert parsed["valid_count"] == 2
    assert parsed["invalid_count"] == 1
    assert parsed["detected_date"] == "27/11/2026"
    assert parsed["rows"][0]["row_number"] == 1
    assert parsed["rows"][0]["name"] == "SAHIBA ANSARI"
    assert parsed["rows"][0]["gender"] == "Female"
    assert parsed["rows"][0]["age"] == "13 Years"
    assert parsed["rows"][1]["gender"] == "Male"
    assert parsed["rows"][1]["age"] == "14 Years"
    assert parsed["rows"][1]["blood_group"] == "A+"

    valid_patients = [
        {
            "name": r["name"],
            "age": r["age"],
            "gender": r["gender"],
            "blood_group": r["blood_group"],
            "report_type": r["report_type"],
        }
        for r in parsed["rows"]
        if r["valid"]
    ]

    comb_res = client.post(
        "/api/generate/batch",
        json={
            "patients": valid_patients,
            "output_format": "combined_docx",
            "shared_date": "27/11/2026",
        },
    )
    assert comb_res.status_code == 200
    comb_text = _extract_doc_text(comb_res.content)
    assert "MISS. SAHIBA ANSARI" in comb_text
    assert "13 Years" in comb_text
    assert "13 Years / F" not in comb_text
    assert "MAST. ROHAN DESHMUKH" in comb_text
    assert "14 Years" in comb_text
    assert "14 Years / M" not in comb_text
    assert "27/11/2026" in comb_text
    assert "B Rh Positive" in comb_text
    assert "A Rh Positive" in comb_text

    zip_res = client.post(
        "/api/generate/batch",
        json={
            "patients": valid_patients,
            "output_format": "zip_docx",
            "shared_date": "27/11/2026",
        },
    )
    assert zip_res.status_code == 200
    with zipfile.ZipFile(io.BytesIO(zip_res.content)) as zf:
        names = zf.namelist()
        assert len(names) == 2
        assert "MISS. SAHIBA ANSARI" in _extract_doc_text(zf.read(names[0]))
        assert "27/11/2026" in _extract_doc_text(zf.read(names[1]))


def test_custom_template_upload_and_reset():
    custom = Document()
    for i in range(4):
        custom.add_heading(f"Copy {i + 1}", level=1)
        custom.add_paragraph("Name: {{name}}")
        custom.add_paragraph("Age: {{age}}")
        custom.add_paragraph("Blood Group: {{blood_group}}")
        if i < 3:
            custom.add_page_break()

    buf = io.BytesIO()
    custom.save(buf)

    try:
        up = client.post(
            "/api/template/upload",
            files={
                "file": (
                    "blood_group_report_100_copies.docx",
                    buf.getvalue(),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            },
        )
        assert up.status_code == 200
        info = up.json()
        assert info["mode"] == "custom"
        assert info["page_count_in_source"] == 4

        gen = client.post(
            "/api/generate/single",
            json={
                "name": "Vikram Rao",
                "age": "45",
                "blood_group": "B-",
                "report_type": "blood_group",
            },
        )
        assert gen.status_code == 200
        txt = _extract_doc_text(gen.content)
        assert "MR. VIKRAM RAO" in txt
        assert "B Rh Negative" in txt
        assert "Copy 2" not in txt
    finally:
        reset = client.post("/api/template/reset")
        assert reset.status_code == 200
        assert reset.json()["mode"] == "default"


def test_label_fallback_and_sample_csv():
    tpl_csv_res = client.get("/api/csv/template")
    assert tpl_csv_res.status_code == 200
    assert "No.,Name,Age,Phone No.,M/F,Blood Group" in tpl_csv_res.text
    assert "SAHIBA" not in tpl_csv_res.text
    # Ensure blank template has only the 3 banner/header lines (no data rows)
    assert len(tpl_csv_res.text.strip().splitlines()) == 3

    sample_res = client.get("/api/csv/sample")
    assert sample_res.status_code == 200
    assert "SAHIBA ANSARI" in sample_res.text

    tpl = Document()
    table = tpl.add_table(rows=3, cols=2)
    table.cell(0, 0).text = "Patient Name"
    table.cell(0, 1).text = "Old Name"
    table.cell(1, 0).text = "Age"
    table.cell(1, 1).text = "99"
    table.cell(2, 0).text = "Blood Group"
    table.cell(2, 1).text = "O-"
    buf = io.BytesIO()
    tpl.save(buf)

    try:
        up = client.post(
            "/api/template/upload",
            files={
                "file": (
                    "label_only.docx",
                    buf.getvalue(),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            },
        )
        assert up.status_code == 200
        gen = client.post(
            "/api/generate/single",
            json={
                "name": "Meera Nair",
                "age": "31",
                "blood_group": "AB+",
                "report_type": "blood_group",
            },
        )
        assert gen.status_code == 200
        txt = _extract_doc_text(gen.content)
        assert "MR. MEERA NAIR" in txt
        assert "31" in txt
        assert "AB Rh Positive" in txt
        assert "Old Name" not in txt
    finally:
        client.post("/api/template/reset")


def test_pdf_single_and_batch_generation():
    single_pdf = client.post(
        "/api/generate/single/pdf",
        json={
            "name": "SAHIBA ANSARI",
            "age": "13 Years",
            "gender": "Female",
            "blood_group": "B+",
            "collection_date": "27/11/2026",
        },
    )
    assert single_pdf.status_code == 200
    assert single_pdf.headers["content-type"] == "application/pdf"
    pages = _read_pdf_pages(single_pdf.content)
    assert len(pages) == 1
    page_text = pages[0]
    assert "MISS. SAHIBA ANSARI" in page_text
    assert "13 Years" in page_text
    assert "13 Years / F" not in page_text
    assert "Age / Gender" not in page_text
    assert "B Rh Positive" in page_text
    assert "27/11/2026" in page_text
    assert "Dr. Rajashree" in page_text

    patients = [
        {"name": "SAHIBA ANSARI", "age": "13 Years", "gender": "Female", "blood_group": "B+"},
        {"name": "ROHAN DESHMUKH", "age": "14 Years", "gender": "Male", "blood_group": "A+"},
    ]
    comb_pdf = client.post(
        "/api/generate/batch",
        json={"patients": patients, "output_format": "combined_pdf", "shared_date": "27/11/2026"},
    )
    assert comb_pdf.status_code == 200
    assert comb_pdf.headers["content-type"] == "application/pdf"
    cpages = _read_pdf_pages(comb_pdf.content)
    assert len(cpages) == 2
    assert "MISS. SAHIBA ANSARI" in cpages[0]
    assert "MAST. ROHAN DESHMUKH" in cpages[1]

    zip_pdf = client.post(
        "/api/generate/batch",
        json={"patients": patients, "output_format": "zip_pdf", "shared_date": "27/11/2026"},
    )
    assert zip_pdf.status_code == 200
    with zipfile.ZipFile(io.BytesIO(zip_pdf.content)) as zf:
        assert len(zf.namelist()) == 2
        assert all(n.endswith(".pdf") for n in zf.namelist())


def test_csv_with_banner_date_above_header_and_numbered_empty_rows():
    csv_data = (
        ",Locus 1st-Dec-2026,,,,\n"
        ",,,,,\n"
        "No,Name,Gender/Age,Class,Phone,Blood Group\n"
        "1,Komal Jadhav,F16,10th,8767643897,A+\n"
        "2,Samiksha Shinde,F16,10th,9011086135,B+\n"
        "154,,,,,\n"
        "155,,,,,\n"
    )
    res = client.post(
        "/api/csv/parse",
        files={"file": ("Book 7(Sheet1).csv", csv_data.encode("utf-8"), "text/csv")},
    )
    assert res.status_code == 200
    parsed = res.json()
    assert parsed["total_rows"] == 2
    assert parsed["valid_count"] == 2
    assert parsed["invalid_count"] == 0
    assert parsed["detected_date"] == "01/12/2026"
    assert parsed["rows"][0]["row_number"] == 1
    assert parsed["rows"][0]["name"] == "KOMAL JADHAV"
    assert parsed["rows"][0]["age"] == "16 Years"
    assert parsed["rows"][0]["gender"] == "Female"
    assert parsed["rows"][1]["row_number"] == 2


def test_csv_with_mf_column_and_locus_pathlab_date():
    csv_data = (
        "No.,Name,Phone No.,Blood Group,M/F,Age,,,,,,,,\n"
        "1,Arushi Rajendra Mandlik,8799803048,B+,F,13,,,,,,,,\n"
        "2,Nagesh Survase,9370783730,O+,M,13,,Locus Pathlab | Date :- 25/Nov/2026,,,,,,\n"
    )
    res = client.post(
        "/api/csv/parse",
        files={"file": ("Locus-25-Nov-2026.csv", csv_data.encode("utf-8"), "text/csv")},
    )
    assert res.status_code == 200
    parsed = res.json()
    assert parsed["total_rows"] == 2
    assert parsed["valid_count"] == 2
    assert parsed["detected_date"] == "25/11/2026"
    assert parsed["rows"][0]["name"] == "ARUSHI RAJENDRA MANDLIK"
    assert parsed["rows"][0]["gender"] == "Female"
    assert parsed["rows"][0]["age"] == "13 Years"
    assert parsed["rows"][1]["gender"] == "Male"

    patients = [
        {
            "name": r["name"],
            "age": r["age"],
            "gender": r["gender"],
            "blood_group": r["blood_group"],
        }
        for r in parsed["rows"]
    ]
    pdf_res = client.post(
        "/api/generate/batch",
        json={"patients": patients, "output_format": "combined_pdf", "shared_date": parsed["detected_date"]},
    )
    assert pdf_res.status_code == 200
    pages = _read_pdf_pages(pdf_res.content)
    assert "MISS. ARUSHI RAJENDRA MANDLIK" in pages[0]
    assert "13 Years" in pages[0]
    assert "13 Years / F" not in pages[0]
    assert "25/11/2026" in pages[0]
    assert "MAST. NAGESH SURVASE" in pages[1]
    assert "13 Years" in pages[1]
    assert "13 Years / M" not in pages[1]


def test_age_and_gender_title_prefixes():
    cases = [
        ({"name": "Rohan Kumar", "age": "17", "gender": "Male"}, "MAST. ROHAN KUMAR"),
        ({"name": "Sunil Jagtap", "age": "18", "gender": "Male"}, "MR. SUNIL JAGTAP"),
        ({"name": "Arushi Mandlik", "age": "13", "gender": "Female"}, "MISS. ARUSHI MANDLIK"),
        ({"name": "Ananya Verma", "age": "18", "gender": "Female"}, "MS. ANANYA VERMA"),
        ({"name": "Mrs. Priya Sharma", "age": "35", "gender": "Female"}, "MRS. PRIYA SHARMA"),
        ({"name": "Alex Jordan", "age": "24", "gender": "Other"}, "MX. ALEX JORDAN"),
    ]
    for payload, expected_name in cases:
        res = client.post("/api/generate/single/pdf", json={**payload, "blood_group": "O+"})
        assert res.status_code == 200
        pages = _read_pdf_pages(res.content)
        assert expected_name in pages[0]


def test_csv_without_gender_omits_name_prefix():
    # Case 1: CSV without any gender column
    no_gender_csv = (
        "No.,Name,Age,Blood Group\n"
        "1,Sahiba Ansari,13,B+\n"
        "2,Rohan Deshmukh,24,O+\n"
    )
    res1 = client.post(
        "/api/csv/parse",
        files={"file": ("no_gender.csv", no_gender_csv.encode("utf-8"), "text/csv")},
    )
    assert res1.status_code == 200
    parsed1 = res1.json()
    assert parsed1["rows"][0]["gender"] == ""
    assert parsed1["rows"][1]["gender"] == ""

    # Case 2: CSV with M/F column where some rows omit gender and others specify it
    mixed_csv = (
        "No.,Name,Age,M/F,Blood Group\n"
        "1,Sahiba Ansari,13,,B+\n"
        "2,Arushi Mandlik,13,F,O+\n"
    )
    res2 = client.post(
        "/api/csv/parse",
        files={"file": ("mixed_gender.csv", mixed_csv.encode("utf-8"), "text/csv")},
    )
    assert res2.status_code == 200
    parsed2 = res2.json()
    assert parsed2["rows"][0]["gender"] == ""
    assert parsed2["rows"][1]["gender"] == "Female"

    patients = [
        {
            "name": r["name"],
            "age": r["age"],
            "gender": r["gender"],
            "blood_group": r["blood_group"],
        }
        for r in parsed2["rows"]
    ]
    pdf_res = client.post(
        "/api/generate/batch",
        json={"patients": patients, "output_format": "combined_pdf", "shared_date": "20/12/2026"},
    )
    assert pdf_res.status_code == 200
    pages = _read_pdf_pages(pdf_res.content)
    assert "Patient Name : SAHIBA ANSARI" in pages[0]
    assert "MR. SAHIBA" not in pages[0]
    assert "MAST. SAHIBA" not in pages[0]
    assert "MISS. SAHIBA" not in pages[0]
    assert "Patient Name : MISS. ARUSHI MANDLIK" in pages[1]

    docx_res = client.post(
        "/api/generate/batch",
        json={"patients": patients, "output_format": "combined_docx", "shared_date": "20/12/2026"},
    )
    assert docx_res.status_code == 200
    doc_text = _extract_doc_text(docx_res.content)
    assert "Patient Name : SAHIBA ANSARI" in doc_text
    assert "MR. SAHIBA" not in doc_text
    assert "MAST. SAHIBA" not in doc_text
    assert "Patient Name : MISS. ARUSHI MANDLIK" in doc_text
