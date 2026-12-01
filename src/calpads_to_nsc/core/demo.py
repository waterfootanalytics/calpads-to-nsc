from __future__ import annotations

import csv
import io
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook

from ..storage import private_output_path, publish_new

DEMO_CALPADS_FILENAME = "Certified_1.23_Harbor_View_Synthetic.csv"
DEMO_REFERENCE_FILENAME = "Account_Reference_Harbor_View_Synthetic.xlsx"
DEMO_SUPPLEMENT_FILENAME = "District_Supplement_Harbor_View_Synthetic.csv"


def _calpads_csv_bytes() -> bytes:
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, lineterminator="\n")
    writer.writerow(
        [
            "SchoolCode",
            "SchoolName",
            "SSID",
            "StudentLegalName",
            "LocalStudentID",
            "BirthDate",
            "EnrollmentExitDate",
            "StudentExitReasonCode",
            "SchoolCompletionStatus",
            "Gender",
            "EthnicityRace",
            "SocioEconomicallyDisadvantaged",
            "ELASStatus",
            "SpecialEducationStatus",
        ]
    )
    rows = [
        (
            "0599010",
            "Harbor View High School",
            "0000000001",
            "Sample, Maya L.",
            "HV1001",
            "2008-03-14",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Female",
            "Hispanic/Latino",
            "Y",
            "RFEP",
            "N",
        ),
        (
            "0599010",
            "Harbor View High School",
            "0000000002",
            "Example, Jordan K.",
            "HV1002",
            "2008-05-22",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Male",
            "White",
            "N",
            "EO",
            "N",
        ),
        (
            "0599010",
            "Harbor View High School",
            "0000000003",
            "Demo, Priya S.",
            "HV1003",
            "2008-01-09",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Female",
            "Asian",
            "N",
            "IFEP",
            "N",
        ),
        (
            "0599010",
            "Harbor View High School",
            "0000000004",
            "Practice, Mateo R.",
            "HV1004",
            "2007-11-30",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Male",
            "Two or More Races",
            "Y",
            "EL",
            "Y",
        ),
        (
            "0599010",
            "Harbor View High School",
            "0000000005",
            "Fixture, Elena T.",
            "HV1005",
            "2008-04-18",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Female",
            "Black/African American",
            "Y",
            "EO",
            "N",
        ),
        (
            "0599020",
            "Bayshore Continuation",
            "0000000006",
            "Synthetic, Devon A.",
            "BC2001",
            "2007-09-05",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Male",
            "Hispanic/Latino",
            "Y",
            "EL",
            "N",
        ),
        (
            "0599020",
            "Bayshore Continuation",
            "0000000007",
            "Testcase, Noor M.",
            "BC2002",
            "2007-08-21",
            "2025-09-19",
            "E230",
            "250 - Adult Ed HS Diploma",
            "Female",
            "White",
            "Y",
            "EO",
            "N",
        ),
        (
            "0599020",
            "Bayshore Continuation",
            "0000000008",
            "Sample, Caleb J.",
            "BC2003",
            "2008-02-11",
            "2026-06-12",
            "E230",
            "320 - Completed Grade 12 w/o Grad",
            "Male",
            "Pacific Islander",
            "N",
            "EO",
            "N",
        ),
        (
            "0599030",
            "Pacific Ridge Academy",
            "0000000009",
            "Example, Sofia V.",
            "PR3001",
            "2008-06-01",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Female",
            "Filipino",
            "N",
            "RFEP",
            "N",
        ),
        (
            "0599030",
            "Pacific Ridge Academy",
            "0000000010",
            "Demo, Ethan W.",
            "PR3002",
            "2008-07-17",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Male",
            "American Indian/Alaska Native",
            "Y",
            "EO",
            "Y",
        ),
        (
            "0599030",
            "Pacific Ridge Academy",
            "0000000011",
            "Fixture, Hannah B.",
            "PR3003",
            "2008-05-03",
            "2026-06-12",
            "E230",
            "100 - HS Diploma",
            "Female",
            "White",
            "N",
            "EO",
            "N",
        ),
        (
            "0599030",
            "Pacific Ridge Academy",
            "0000000012",
            "Practice, Lucas N.",
            "PR3004",
            "2008-02-27",
            "2026-06-12",
            "E230",
            "120 - Special Ed Cert",
            "Male",
            "Hispanic/Latino",
            "Y",
            "EL",
            "Y",
        ),
    ]
    writer.writerows(rows)
    return buffer.getvalue().encode("utf-8")


def _reference_xlsx_bytes() -> bytes:
    buffer = io.BytesIO()
    with closing(Workbook()) as book:
        sheet = book.active
        assert sheet is not None
        for row in (
            ("Organization Name:", "Harbor View Unified School District (Synthetic Demo)"),
            ("Service Agreement/Account Number:", "009901"),
            ("Total High School Count:", 4),
            ("ACT Code", "HS Operating Status", "High School Name"),
            ("059901", "OPEN", "HARBOR VIEW HIGH SCHOOL"),
            ("059902", "OPEN", "BAYSHORE CONTINUATION HIGH"),
            ("059903", "OPEN", "PACIFIC RIDGE ACADEMY"),
            ("059904", "CLOSED", "OAKWOOD EVENING HIGH"),
        ):
            sheet.append(row)
        book.save(buffer)
    return buffer.getvalue()


def _supplement_csv_bytes() -> bytes:
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, lineterminator="\n")
    writer.writerow(
        [
            "SSID",
            "GraduationDate",
            "FERPABlock",
            "HighSchoolMathAssessment",
            "HighSchoolELAAssessment",
            "MathSemesters",
            "DualEnrollment",
            "ProgramCode",
        ]
    )
    rows = [
        ("0000000001", "2026-06-10", "N", "3", "3", "8", "Y", "STEM.SEAL"),
        ("0000000002", "2026-06-10", "N", "2", "2", "6", "N", ""),
        ("0000000003", "2026-06-10", "Y", "3", "3", "8", "Y", "AP"),
        ("0000000004", "2026-06-10", "N", "2", "1", "6", "N", "AVID"),
        ("0000000005", "2026-06-10", "", "2", "3", "6", "N", ""),
        ("0000000006", "2026-06-11", "N", "1", "2", "6", "N", ""),
        ("0000000007", "2025-08-10", "N", "", "", "4", "N", "ADULT_ED"),
        ("0000000009", "2026-06-10", "N", "3", "3", "8", "Y", "DUAL"),
        ("0000000010", "2026-06-10", "N", "2", "2", "6", "N", ""),
        ("0000000011", "2026-06-10", "N", "3", "2", "8", "N", ""),
    ]
    writer.writerows(rows)
    return buffer.getvalue().encode("utf-8")


def synthetic_demo_files() -> dict[str, bytes]:
    """Return synthetic, non-sensitive demo input files keyed by filename."""
    return {
        DEMO_CALPADS_FILENAME: _calpads_csv_bytes(),
        DEMO_REFERENCE_FILENAME: _reference_xlsx_bytes(),
        DEMO_SUPPLEMENT_FILENAME: _supplement_csv_bytes(),
    }


def create_synthetic_demo(target_dir: Path) -> dict[str, Path]:
    """Write synthetic demo inputs under ``target_dir / 'input'``."""
    input_dir = target_dir / "input"
    input_dir.mkdir(mode=0o700, parents=True, exist_ok=True)
    written: dict[str, Path] = {}
    for filename, payload in synthetic_demo_files().items():
        destination = input_dir / filename
        if destination.exists():
            raise FileExistsError(f"Demo file already exists at {destination}. Choose a new folder.")
        with private_output_path(input_dir, suffix=destination.suffix) as temp:
            temp.write_bytes(payload)
            publish_new(temp, destination)
        written[filename] = destination
    return written
