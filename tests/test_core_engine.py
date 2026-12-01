import csv
import hashlib
import io
import tempfile
import unittest
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook

from calpads_to_nsc.core import (
    ConversionOptions,
    CrosswalkState,
    NamedBytes,
    SchoolMatchEntry,
    build_crosswalk,
    crosswalk_to_excel_bytes,
    excel_bytes_to_crosswalk,
    inspect_inputs,
    run_conversion,
    verify_graduates_text,
)
from calpads_to_nsc.reference_sheet import read_reference


def _csv_bytes(headers: list[str], rows: list[list[str]]) -> bytes:
    buf = io.StringIO(newline="")
    writer = csv.writer(buf, lineterminator="\n")
    writer.writerow(headers)
    writer.writerows(rows)
    return buf.getvalue().encode("utf-8")


def _reference_bytes(schools: list[tuple[str, str, str]]) -> bytes:
    buf = io.BytesIO()
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.append(["Organization Name:", "Core Test District"])
        sheet.append(["Service Agreement/Account Number:", "004321"])
        sheet.append(["Total High School Count:", len(schools)])
        sheet.append(["ACT Code", "HS Operating Status", "High School Name"])
        for code, status, name in schools:
            sheet.append([code, status, name])
        book.save(buf)
    return buf.getvalue()


BASE_HEADERS = [
    "SchoolName",
    "SSID",
    "StudentLegalName",
    "LocalStudentID",
    "BirthDate",
    "EnrollmentExitDate",
    "StudentExitReasonCode",
    "SchoolCompletionStatus",
]


class CoreEngineTest(unittest.TestCase):
    def test_inspect_and_roundtrip_crosswalk_json_and_excel(self) -> None:
        calpads = NamedBytes(
            "cohort.csv",
            _csv_bytes(
                BASE_HEADERS,
                [
                    [
                        "Harbor HS",
                        "0000000101",
                        "Sample, Alex R.",
                        "L101",
                        "2008-03-01",
                        "2026-06-10",
                        "E230",
                        "100 - HS Diploma",
                    ],
                    [
                        "Valley Alt",
                        "0000000102",
                        "Example, Sam T.",
                        "L102",
                        "2008-04-02",
                        "2026-06-10",
                        "E230",
                        "100 - HS Diploma",
                    ],
                ],
            ),
        )
        ref_bytes = _reference_bytes([("112233", "OPEN", "HARBOR HS"), ("112234", "OPEN", "VALLEY ALTERNATIVE HIGH")])
        ref = NamedBytes("Account.xlsx", ref_bytes)

        inspected = inspect_inputs([calpads], ref)
        self.assertTrue(inspected.ok)
        self.assertEqual(inspected.reporting_year, 2026)
        self.assertEqual(inspected.total_calpads_rows, 2)
        assert inspected.crosswalk is not None
        assert inspected.reference is not None
        self.assertEqual(inspected.crosswalk.schools["Harbor HS"].status, "matched")
        self.assertEqual(inspected.crosswalk.schools["Valley Alt"].status, "unmatched")

        roundtripped = CrosswalkState.from_json(inspected.crosswalk.to_json())
        self.assertEqual(roundtripped.schools["Harbor HS"].act_code, "112233")

        updated_schools = dict(roundtripped.schools)
        updated_schools["Valley Alt"] = SchoolMatchEntry(
            calpads_name="Valley Alt",
            status="matched",
            act_code="112234",
            nsc_school_name="VALLEY ALTERNATIVE HIGH",
        )
        completed = CrosswalkState(
            reference_fingerprint=roundtripped.reference_fingerprint,
            organization_name=roundtripped.organization_name,
            account_number=roundtripped.account_number,
            reporting_year=roundtripped.reporting_year,
            schools=updated_schools,
        )
        xlsx = crosswalk_to_excel_bytes(completed, inspected.reference)
        parsed = excel_bytes_to_crosswalk(
            xlsx,
            inspected.calpads_schools,
            inspected.reference,
            inspected.reference_fingerprint,
            reporting_year=2026,
        )
        self.assertEqual(parsed.schools["Valley Alt"].act_code, "112234")

    def test_multi_error_collection_reports_all_bad_rows_in_single_run(self) -> None:
        calpads = NamedBytes(
            "bad_cohort.csv",
            _csv_bytes(
                BASE_HEADERS,
                [
                    ["Harbor HS", "123", "Sample, Alex", "L1", "2008-03-01", "2026-06-10", "E230", "100"],
                    ["Harbor HS", "0000000102", "Example, Sam", "BAD-ID!", "2008-03-01", "2026-06-10", "E230", "100"],
                    ["Harbor HS", "0000000103", "Demo, Pat", "L3", "not-a-date", "2026-06-10", "E230", "100"],
                ],
            ),
        )
        ref = NamedBytes("Account.xlsx", _reference_bytes([("112233", "OPEN", "HARBOR HS")]))
        inspected = inspect_inputs([calpads], ref)
        assert inspected.crosswalk is not None
        result = run_conversion(
            [calpads],
            ref,
            inspected.crosswalk,
            ConversionOptions(transmission_date="20260701", confirm_no_ferpa_blocks=True),
        )
        self.assertFalse(result.ok)
        row_errors = [issue for issue in result.issues if issue.code == "row_error"]
        self.assertEqual([issue.row for issue in row_errors], [2, 3, 4])

    def test_collects_pending_decisions_and_enforces_ferpa_confirmation(self) -> None:
        calpads = NamedBytes(
            "decisions.csv",
            _csv_bytes(
                BASE_HEADERS,
                [
                    ["Harbor HS", "0000000201", "Sample, Nia", "L1", "2008-03-01", "2026-06-10", "E230", "250"],
                    ["Harbor HS", "0000000202", "Example, Leo", "L2", "2008-04-01", "2026-06-10", "E230", "100"],
                ],
            ),
        )
        supplement = NamedBytes(
            "sup.csv",
            _csv_bytes(["SSID", "GraduationDate"], [["0000000202", "2025-08-10"]]),
        )
        ref = NamedBytes("Account.xlsx", _reference_bytes([("112233", "OPEN", "HARBOR HS")]))
        inspected = inspect_inputs([calpads], ref, supplement)
        assert inspected.crosswalk is not None

        first = run_conversion(
            [calpads],
            ref,
            inspected.crosswalk,
            ConversionOptions(transmission_date="20260701"),
            supplement_input=supplement,
        )
        self.assertFalse(first.ok)
        self.assertEqual({d.kind for d in first.pending_decisions}, {"completion", "date_out_of_cycle"})
        self.assertTrue(any(i.code == "ferpa_confirmation_required" for i in first.issues))

        resolved = {
            d.key: ("Regular Diploma" if d.kind == "completion" else "supplement") for d in first.pending_decisions
        }
        second = run_conversion(
            [calpads],
            ref,
            inspected.crosswalk,
            ConversionOptions(
                transmission_date="20260701",
                confirm_no_ferpa_blocks=True,
                saved_decisions=resolved,
            ),
            supplement_input=supplement,
        )
        self.assertTrue(second.ok, second.issues)
        self.assertEqual(len(second.rows), 4)
        self.assertIn("20250810", second.text_content)

    def test_shared_act_codes_require_explicit_opt_in(self) -> None:
        calpads = NamedBytes(
            "shared.csv",
            _csv_bytes(
                BASE_HEADERS,
                [
                    ["Main Campus", "0000000301", "Sample, Ada", "L1", "2008-01-01", "2026-06-10", "E230", "100"],
                    ["Alt Program", "0000000302", "Example, Max", "L2", "2008-02-01", "2026-06-10", "E230", "100"],
                ],
            ),
        )
        ref_bytes = _reference_bytes([("112233", "OPEN", "MAIN CAMPUS")])
        ref = NamedBytes("Account.xlsx", ref_bytes)
        with tempfile.TemporaryDirectory() as tmp:
            ref_path = Path(tmp) / "Account.xlsx"
            ref_path.write_bytes(ref_bytes)
            ref_obj = read_reference(ref_path)
            digest = hashlib.sha256(ref_bytes).hexdigest()

        cw = build_crosswalk(
            ["Main Campus", "Alt Program"],
            ref_obj,
            digest,
            reporting_year=2026,
            allow_shared_act_codes=False,
        )
        updated = CrosswalkState(
            reference_fingerprint=cw.reference_fingerprint,
            organization_name=cw.organization_name,
            account_number=cw.account_number,
            reporting_year=2026,
            allow_shared_act_codes=False,
            schools={
                "Main Campus": SchoolMatchEntry("Main Campus", "matched", "112233", "MAIN CAMPUS"),
                "Alt Program": SchoolMatchEntry("Alt Program", "matched", "112233", "MAIN CAMPUS"),
            },
        )
        blocked = run_conversion(
            [calpads],
            ref,
            updated,
            ConversionOptions(transmission_date="20260701", confirm_no_ferpa_blocks=True),
        )
        self.assertFalse(blocked.ok)
        self.assertTrue(any(i.code == "duplicate_act_code" for i in blocked.issues))

        allowed = run_conversion(
            [calpads],
            ref,
            updated,
            ConversionOptions(
                transmission_date="20260701",
                confirm_no_ferpa_blocks=True,
                allow_shared_act_codes=True,
            ),
        )
        self.assertTrue(allowed.ok, allowed.issues)
        self.assertTrue(any(i.code == "shared_act_code" and i.severity == "warning" for i in allowed.issues))

    def test_verify_graduates_text_collects_multiple_errors(self) -> None:
        bad_text = "\r\n".join(
            [
                "PH3\t004321\tCore Test District\tP\t20260701\t2026",
                "PD3\tNO SSN\tAda\t\tSample\t\t\t\t20080101\tL1\tInvalid Diploma\t20260610\tN\tMAIN\t112233"
                + "\t" * 13
                + "ED",
                "PD3\tNO SSN\tMax\t\tExample\t\t\t\t20080201\tL2\tRegular Diploma\t20260610\tX\tMAIN\tBADACT"
                + "\t" * 13
                + "ED",
            ]
        )
        ok, issues, _, count = verify_graduates_text(bad_text)
        self.assertFalse(ok)
        self.assertEqual(count, 2)
        self.assertGreaterEqual(len(issues), 3)
