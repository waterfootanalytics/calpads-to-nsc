# Release notes

## 1.1.0 · December 1, 2026

- Added a headless, typed Python library API (`calpads_to_nsc.core`) supporting in-memory byte inputs, JSON crosswalks, multi-error validation, and multi-decision collection.
- Added pure-Python PDF Account Reference Sheet extraction (`pypdf`) as an automatic fallback when Poppler's `pdftotext` is not installed.
- Added `--create-demo DIR` and `create_synthetic_demo` for 60-second testing with 100% synthetic inputs.
- Added opt-in `--allow-shared-act-codes` support for districts/charters authorized to map multiple CALPADS campuses to one ACT code.
- Fixed free-text exclusion reason prompts so entering `"done"` does not exit the terminal review.

## 1.0.0 · November 24, 2026

Prepare StudentTracker for High Schools Graduates files from certified CALPADS 1.23 exports.

- Match campuses to the Clearinghouse Account Reference Sheet and save the reviewed workbook.
- Review credential types, school exclusions, diploma dates, FERPA blocks, and optional demographic and program fields.
- Generate a Graduate test file or a full graduates file. Check a saved text file and follow the submission instructions in Terminal.

[Getting started](README.md) · [File formats and sources](docs/file-formats.md)
