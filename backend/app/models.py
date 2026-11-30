from typing import Literal, Optional
from pydantic import BaseModel, Field, field_validator


VALID_BLOOD_GROUPS = ["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]


def normalize_blood_group(value: str) -> str:
    cleaned = value.strip().upper().replace(" ", "")
    aliases = {
        "APOS": "A+",
        "APOSITIVE": "A+",
        "A+VE": "A+",
        "ANEG": "A-",
        "ANEGATIVE": "A-",
        "A-VE": "A-",
        "BPOS": "B+",
        "BPOSITIVE": "B+",
        "B+VE": "B+",
        "BNEG": "B-",
        "BNEGATIVE": "B-",
        "B-VE": "B-",
        "ABPOS": "AB+",
        "ABPOSITIVE": "AB+",
        "AB+VE": "AB+",
        "ABNEG": "AB-",
        "ABNEGATIVE": "AB-",
        "AB-VE": "AB-",
        "OPOS": "O+",
        "OPOSITIVE": "O+",
        "O+VE": "O+",
        "ONEG": "O-",
        "ONEGATIVE": "O-",
        "O-VE": "O-",
    }
    return aliases.get(cleaned, value.strip().upper())


class PatientRecord(BaseModel):
    name: str = Field(..., min_length=1, max_length=140, description="Patient full name")
    age: str = Field(..., min_length=1, max_length=40, description="Patient age")
    gender: str = Field(default="Male", max_length=20)
    blood_group: str = Field(default="O+", max_length=30, description="Blood group")
    report_type: Literal["blood_group", "glucose_fasting"] = "blood_group"
    test_value: Optional[str] = Field(default=None, max_length=40)
    referral_doctor: Optional[str] = Field(default="SELF", max_length=80)
    patient_type: Optional[str] = Field(default="Direct", max_length=40)
    sample_id: Optional[str] = Field(default="433", max_length=40)
    collection_date: Optional[str] = Field(default=None, max_length=40)
    report_date: Optional[str] = Field(default=None, max_length=40)

    @field_validator("name")
    @classmethod
    def clean_name(cls, v: str) -> str:
        cleaned = v.strip()
        if not cleaned:
            raise ValueError("Patient name cannot be empty")
        return cleaned

    @field_validator("age")
    @classmethod
    def clean_age(cls, v: str) -> str:
        cleaned = str(v).strip()
        if not cleaned:
            raise ValueError("Patient age cannot be empty")
        return cleaned

    @field_validator("blood_group")
    @classmethod
    def clean_blood_group(cls, v: str) -> str:
        if not v or not v.strip():
            return ""
        return normalize_blood_group(v)


class BatchGenerateRequest(BaseModel):
    patients: list[PatientRecord] = Field(..., min_length=1)
    output_format: Literal["combined_docx", "zip_docx", "combined_pdf", "zip_pdf"] = "combined_docx"
    shared_date: Optional[str] = Field(default=None, max_length=40)


class CsvRowPreview(BaseModel):
    row_number: int
    name: str
    age: str
    gender: str = "Male"
    blood_group: str = ""
    report_type: Literal["glucose_fasting", "blood_group"] = "blood_group"
    test_value: Optional[str] = None
    referral_doctor: Optional[str] = "SELF"
    sample_id: Optional[str] = None
    collection_date: Optional[str] = None
    report_date: Optional[str] = None
    valid: bool
    error: Optional[str] = None


class CsvParseResponse(BaseModel):
    total_rows: int
    valid_count: int
    invalid_count: int
    detected_columns: list[str]
    detected_date: Optional[str] = None
    rows: list[CsvRowPreview]


class TemplateInfoResponse(BaseModel):
    mode: Literal["default", "custom"]
    filename: str
    placeholders_found: list[str]
    page_count_in_source: int
