import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from calpads_to_nsc.core import (
    DEMO_CALPADS_FILENAME,
    DEMO_REFERENCE_FILENAME,
    DEMO_SUPPLEMENT_FILENAME,
    ConversionOptions,
    CrosswalkState,
    NamedBytes,
    SchoolMatchEntry,
    create_synthetic_demo,
    inspect_inputs,
    run_conversion,
    synthetic_demo_files,
    verify_graduates_text,
)


class DemoTest(unittest.TestCase):
    def test_synthetic_demo_end_to_end_pipeline(self) -> None:
        files = synthetic_demo_files()
        calpads = NamedBytes(DEMO_CALPADS_FILENAME, files[DEMO_CALPADS_FILENAME])
        ref = NamedBytes(DEMO_REFERENCE_FILENAME, files[DEMO_REFERENCE_FILENAME])
        sup = NamedBytes(DEMO_SUPPLEMENT_FILENAME, files[DEMO_SUPPLEMENT_FILENAME])

        inspected = inspect_inputs([calpads], ref, sup)
        self.assertTrue(inspected.ok, inspected.issues)
        self.assertEqual(inspected.reporting_year, 2026)
        self.assertEqual(inspected.total_calpads_rows, 12)
        assert inspected.crosswalk is not None

        schools = dict(inspected.crosswalk.schools)
        self.assertEqual(schools["Bayshore Continuation"].status, "unmatched")
        schools["Bayshore Continuation"] = SchoolMatchEntry(
            calpads_name="Bayshore Continuation",
            status="matched",
            act_code="059902",
            nsc_school_name="BAYSHORE CONTINUATION HIGH",
        )
        crosswalk = CrosswalkState(
            reference_fingerprint=inspected.crosswalk.reference_fingerprint,
            organization_name=inspected.crosswalk.organization_name,
            account_number=inspected.crosswalk.account_number,
            reporting_year=inspected.crosswalk.reporting_year,
            schools=schools,
        )

        first = run_conversion(
            [calpads],
            ref,
            crosswalk,
            ConversionOptions(transmission_date="20261001"),
            supplement_input=sup,
        )
        self.assertFalse(first.ok)
        self.assertEqual({d.kind for d in first.pending_decisions}, {"completion", "date_out_of_cycle"})

        decisions = {
            d.key: ("Regular Diploma" if d.kind == "completion" else "supplement") for d in first.pending_decisions
        }
        full = run_conversion(
            [calpads],
            ref,
            crosswalk,
            ConversionOptions(
                transmission_date="20261001",
                include_demographics=True,
                use_special_education_for_disability=True,
                saved_decisions=decisions,
            ),
            supplement_input=sup,
        )
        self.assertTrue(full.ok, full.issues)
        assert full.summary is not None
        self.assertEqual(full.summary.eligible_graduates, 10)
        ok, issues, _, count = verify_graduates_text(full.text_content)
        self.assertTrue(ok, issues)
        self.assertEqual(count, 10)

    def test_create_demo_cli_and_refusal_to_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "demo_workspace"
            proc = subprocess.run(
                [sys.executable, "-m", "calpads_to_nsc", "--create-demo", str(target)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertIn("Synthetic demo inputs created", proc.stdout)
            self.assertTrue((target / "input" / "Certified_1.23_Harbor_View_Synthetic.csv").is_file())
            with self.assertRaises(FileExistsError):
                create_synthetic_demo(target)
