import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl.xml
from test_reference_sheet import write_text_pdf

from calpads_to_nsc.core import NamedBytes, inspect_inputs
from calpads_to_nsc.generate import ValidationError
from calpads_to_nsc.reference_sheet import read_reference
from calpads_to_nsc.terminal_input import answer


class SecurityInvariantsTest(unittest.TestCase):
    def test_defusedxml_enabled_for_openpyxl(self) -> None:
        self.assertTrue(openpyxl.xml.DEFUSEDXML)

    def test_pure_python_pypdf_fallback_reads_pdf_without_pdftotext(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = Path(tmp) / "Account_Reference.pdf"
            write_text_pdf(
                pdf_path,
                [
                    "Account Name: Pure Python District",
                    "Account Number: 0045",
                    "Participating Organizations: 1",
                    f"{'# Type Name':40}City          State ACT Code District Status",
                    f"{'1 HIGH SCHOOL BAY':40}Any City      CA    012345   DISTRICT OPEN",
                ],
            )
            with patch.dict(os.environ, {"PATH": ""}):
                ref = read_reference(pdf_path)
            self.assertEqual(ref["account_number"], "0045")
            self.assertEqual(ref["schools"], {"012345": "BAY"})

    def test_named_bytes_rejects_path_traversal(self) -> None:
        bad = NamedBytes("../escape.csv", b"SchoolName\n")
        with self.assertRaises(ValidationError):
            inspect_inputs([bad])

    def test_answer_allows_done_text_when_allow_done_exit_is_false(self) -> None:
        with patch("builtins.input", return_value="done"):
            self.assertEqual(answer("Reason > ", allow_done_exit=False), "done")
