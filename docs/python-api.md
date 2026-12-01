# Python API (`calpads_to_nsc.core`)

`calpads_to_nsc.core` provides a headless, typed Python API for embedding CALPADS-to-NSC validation and generation inside web applications, cloud jobs, or notebooks without terminal I/O.

## Core workflow

```python
from pathlib import Path
from calpads_to_nsc.core import (
    ConversionOptions,
    NamedBytes,
    inspect_inputs,
    run_conversion,
    verify_graduates_text,
)

# 1. Inspect local paths or in-memory uploaded bytes
inspection = inspect_inputs(
    report_inputs=[NamedBytes("cohort.csv", calpads_bytes)],
    reference_input=NamedBytes("account.xlsx", reference_bytes),
    supplement_input=NamedBytes("supplement.csv", supplement_bytes),
)

# 2. Complete or adjust school matches in inspection.crosswalk (JSON-serializable)
crosswalk = inspection.crosswalk

# 3. Validate and collect all row errors & pending decisions in one pass
result = run_conversion(
    report_inputs=[NamedBytes("cohort.csv", calpads_bytes)],
    reference_input=NamedBytes("account.xlsx", reference_bytes),
    crosswalk=crosswalk,
    supplement_input=NamedBytes("supplement.csv", supplement_bytes),
    options=ConversionOptions(
        transmission_date="20260701",
        include_demographics=True,
        confirm_no_ferpa_blocks=False,
    ),
)

if result.ok:
    Path(result.filename_suggestion).write_text(result.text_content, encoding="utf-8", newline="")
```

## Key functions and models

- `inspect_inputs(...) -> InspectionResult`: Identifies reporting year, campuses, demographics, reference sheet metadata, supplement columns, and initial suggested `CrosswalkState`.
- `build_crosswalk(...) -> CrosswalkState`: Builds or updates a JSON-serializable `CrosswalkState`.
- `crosswalk_to_excel_bytes(...)` / `excel_bytes_to_crosswalk(...)`: Optional `.xlsx` workbook import/export adapters.
- `run_conversion(...) -> ConversionResult`: Collects up to `max_issues` validation errors and all `PendingDecision` prompts in a single pass, then builds and verifies the `PH3`/`PD3`/`PT3` submission text.
- `verify_graduates_text(...)`: Standalone multi-error verification for `.txt` payloads.
- `synthetic_demo_files()` / `create_synthetic_demo(target_dir)`: Generates 100% synthetic test fixtures.
