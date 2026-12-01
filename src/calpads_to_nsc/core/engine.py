from __future__ import annotations

import csv
import hashlib
import io
import re
import tempfile
from collections.abc import Iterator, Mapping, Sequence
from contextlib import closing, contextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Any, cast
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook

from ..crosswalk import (
    EXCLUDE,
    FLAG,
    add_workbook_sources,
    choices,
    create_review_sheets,
    exact_choice,
    fill_school_rows,
    suggestion,
    valid_reason,
    workbook_metadata,
)
from ..crosswalk import (
    decisions as workbook_decisions,
)
from ..decision_store import fingerprint
from ..demographics import demographic_values
from ..generate import DIPLOMAS, DetailColumn, ValidationError, day, require, submission
from ..graduates import (
    DEFAULT_DIPLOMAS,
    completion_code,
    graduate_detail,
    graduate_test_sample,
    student_identifier,
)
from ..programs import valid_program_code
from ..reference_sheet import AccountReference, read_reference, registered_name
from ..reports import (
    completion_year_label,
    cycle_for_exit,
    demographic_headers,
    record_unique,
    report_date,
    report_files,
    report_records,
    report_schools,
    validate_ssid,
)
from ..reports import (
    reporting_year as infer_reporting_year,
)
from ..saved_file import (
    ALLOWED,
    ASSESSMENTS,
    PATTERNS,
    SCHOOL_NOTICE,
    column_label,
    given_name_warning,
    header_values,
)
from ..supplement import DateSelection, Supplement, read_supplement
from .models import (
    CohortSummary,
    ConversionOptions,
    ConversionResult,
    CrosswalkState,
    InspectionResult,
    NamedBytes,
    PendingDecision,
    SchoolMatchEntry,
    ValidationIssue,
)

InputItem = Path | NamedBytes


def _safe_filename(name: str) -> str:
    cleaned = name.strip()
    if not cleaned or cleaned in {".", ".."} or "/" in cleaned or "\\" in cleaned or "\x00" in cleaned:
        raise ValidationError("Invalid input filename.")
    if Path(cleaned).name != cleaned:
        raise ValidationError("Invalid input filename.")
    return cleaned


@contextmanager
def _materialize_inputs(
    report_inputs: InputItem | Sequence[InputItem],
    reference_input: InputItem | None = None,
    supplement_input: InputItem | None = None,
) -> Iterator[tuple[list[Path], Path | None, Path | None]]:
    items = [report_inputs] if isinstance(report_inputs, (Path, NamedBytes)) else list(report_inputs)
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        report_paths: list[Path] = []
        for index, item in enumerate(items):
            if isinstance(item, Path):
                report_paths.extend(report_files(item))
            else:
                target = root / f"report_{index}" / _safe_filename(item.name)
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(item.data)
                report_paths.append(target)
        ref_path = _write_optional_item(root / "reference", reference_input)
        sup_path = _write_optional_item(root / "supplement", supplement_input)
        yield report_paths, ref_path, sup_path


def _write_optional_item(folder: Path, item: InputItem | None) -> Path | None:
    if item is None:
        return None
    if isinstance(item, Path):
        return item
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / _safe_filename(item.name)
    target.write_bytes(item.data)
    return target


def _issue_from_exception(exc: Exception, *, code: str = "validation_error", source: str = "") -> ValidationIssue:
    message = str(exc) if isinstance(exc, ValidationError) else _friendly_exception_message(exc)
    extracted_source, extracted_row, clean_msg = _split_located_message(message, default_source=source)
    return ValidationIssue(
        severity="error",
        code=code,
        message=clean_msg,
        source=extracted_source,
        row=extracted_row,
    )


def _friendly_exception_message(exc: Exception) -> str:
    if isinstance(exc, FileNotFoundError):
        filename = Path(exc.filename).name if exc.filename else "selected input"
        return f"File or folder not found: {filename}."
    if isinstance(exc, (csv.Error, UnicodeError)):
        return "Check the text export encoding. Save with UTF-8 or UTF-16 encoding."
    if isinstance(exc, (BadZipFile, ParseError)):
        return "The Excel workbook could not be read. Export a fresh .xlsx copy."
    return "Unable to read the selected input. Check its format and try again."


def _split_located_message(message: str, *, default_source: str = "") -> tuple[str, int | None, str]:
    lines = message.splitlines()
    if len(lines) >= 2 and " · " in lines[0]:
        source_part = lines[0].split(" · ", 1)[1].strip()
        row_match = re.match(r"^Row\s+(\d+)\s+·\s+(.+)$", lines[1])
        if row_match:
            tail = "\n".join(lines[2:])
            body = row_match.group(2) + (f"\n{tail}" if tail else "")
            return source_part, int(row_match.group(1)), body
        return source_part, None, "\n".join(lines[1:])
    return default_source, None, message


def _previous_entry(
    label: str,
    previous: CrosswalkState | None,
    reference_digest: str,
    reporting_year: int | None,
    hint: str,
    schools: Mapping[str, str],
) -> SchoolMatchEntry | None:
    if previous is None or previous.reference_fingerprint != reference_digest:
        return None
    entry = previous.schools.get(label)
    if entry is None:
        return None
    if entry.status == "excluded" and reporting_year is not None and previous.reporting_year != reporting_year:
        return None
    if entry.status == "matched" and entry.act_code not in schools:
        return None
    nsc_name = schools[entry.act_code] if entry.status == "matched" else entry.nsc_school_name
    return SchoolMatchEntry(
        calpads_name=label,
        status=entry.status,
        act_code=entry.act_code,
        nsc_school_name=nsc_name,
        suggested_choice=hint,
        exclusion_reason=entry.exclusion_reason,
        exclusion_confirmed=entry.exclusion_confirmed,
    )


def build_crosswalk(
    calpads_schools: Sequence[str] | set[str],
    reference: AccountReference,
    reference_digest: str,
    *,
    reporting_year: int | None = None,
    previous: CrosswalkState | None = None,
    allow_shared_act_codes: bool = False,
) -> CrosswalkState:
    """Build or refresh a JSON-serializable school crosswalk from CALPADS campuses and an NSC sheet."""
    entries: dict[str, SchoolMatchEntry] = {}
    ref_schools = reference["schools"]
    code_lookup = choices(reference)
    for label in sorted(calpads_schools):
        hint = str(suggestion(label, reference))
        prior = _previous_entry(label, previous, reference_digest, reporting_year, hint, ref_schools)
        if prior is not None:
            entries[label] = prior
            continue
        exact = exact_choice(label, reference)
        if exact and exact in code_lookup:
            code = str(code_lookup[exact])
            entries[label] = SchoolMatchEntry(
                calpads_name=label,
                status="matched",
                act_code=code,
                nsc_school_name=ref_schools[code],
                suggested_choice=hint,
            )
        else:
            entries[label] = SchoolMatchEntry(
                calpads_name=label,
                status="unmatched",
                suggested_choice=hint,
            )
    return CrosswalkState(
        reference_fingerprint=reference_digest,
        organization_name=reference["organization_name"],
        account_number=reference["account_number"],
        reporting_year=reporting_year,
        allow_shared_act_codes=allow_shared_act_codes,
        schools=entries,
    )


def crosswalk_to_excel_bytes(crosswalk: CrosswalkState, reference: AccountReference) -> bytes:
    """Export a ``CrosswalkState`` to an Excel review workbook (.xlsx) byte payload."""
    directory = choices(reference)
    saved: dict[str, tuple[str | None, str | None, str | None]] = {}
    for label, entry in crosswalk.schools.items():
        if entry.status == "matched" and entry.act_code in reference["schools"]:
            choice = f"{reference['schools'][entry.act_code]} ({entry.act_code})"
            saved[label] = (choice, None, None)
        elif entry.status == "excluded":
            saved[label] = (EXCLUDE, entry.exclusion_reason or None, "EXCLUDE" if entry.exclusion_confirmed else None)
        elif entry.status == "flagged":
            saved[label] = (FLAG, None, None)
        else:
            saved[label] = (None, None, None)
    buffer = io.BytesIO()
    with closing(create_workbook_object(reference, crosswalk, directory, saved)) as book:
        book.save(buffer)
    return buffer.getvalue()


def create_workbook_object(
    reference: AccountReference,
    crosswalk: CrosswalkState,
    directory: dict[str, str],
    saved: dict[str, tuple[str | None, str | None, str | None]],
) -> Any:
    """Build an in-memory openpyxl Workbook for optional Excel school review."""
    from openpyxl import Workbook

    book = Workbook()
    book.properties.creator = "CALPADS to NSC"
    sheet = create_review_sheets(book, reference, False)
    add_workbook_sources(book, reference, crosswalk.reference_fingerprint, False, directory, crosswalk.reporting_year)
    fill_school_rows(sheet, set(crosswalk.schools), reference, saved)
    return book


def excel_bytes_to_crosswalk(
    data: bytes,
    calpads_schools: Sequence[str] | set[str],
    reference: AccountReference,
    reference_digest: str,
    *,
    reporting_year: int | None = None,
    allow_shared_act_codes: bool = False,
) -> CrosswalkState:
    """Parse an uploaded Excel review workbook (.xlsx) into a ``CrosswalkState``."""
    labels = set(calpads_schools)
    directory = choices(reference)
    ref_schools = reference["schools"]
    entries: dict[str, SchoolMatchEntry] = {}
    with closing(load_workbook(io.BytesIO(data), read_only=True, data_only=False, keep_links=False)) as book:
        meta = workbook_metadata(book)
        require(
            meta.get("Reference sheet fingerprint") == reference_digest,
            "Account reference sheet changed. Start a fresh school review.",
        )
        wb_year = meta.get("Reporting cycle")
        for row_num, label, pick, reason, confirmation in workbook_decisions(book):
            require(label in labels and label not in entries, f"Review row {row_num} has an unexpected campus.")
            entries[label] = _entry_from_excel_row(
                label, pick, reason, confirmation, directory, ref_schools, reference, wb_year, reporting_year
            )
    require(entries.keys() == labels, "Report schools changed or a row was removed. Rebuild the crosswalk.")
    return CrosswalkState(
        reference_fingerprint=reference_digest,
        organization_name=reference["organization_name"],
        account_number=reference["account_number"],
        reporting_year=reporting_year if reporting_year is not None else wb_year,
        allow_shared_act_codes=allow_shared_act_codes,
        schools=entries,
    )


def _entry_from_excel_row(
    label: str,
    pick: Any,
    reason: Any,
    confirmation: Any,
    directory: dict[str, str],
    ref_schools: Mapping[str, str],
    reference: AccountReference,
    wb_year: Any,
    reporting_year: int | None,
) -> SchoolMatchEntry:
    hint = str(suggestion(label, reference))
    if pick == EXCLUDE:
        if reporting_year is not None and wb_year != reporting_year:
            raise ValidationError("A saved exclusion belongs to another cycle. Start a fresh school review.")
        return SchoolMatchEntry(
            calpads_name=label,
            status="excluded",
            suggested_choice=hint,
            exclusion_reason=str(reason or "").strip(),
            exclusion_confirmed=confirmation == "EXCLUDE",
        )
    if pick == FLAG:
        return SchoolMatchEntry(calpads_name=label, status="flagged", suggested_choice=hint)
    if pick in directory:
        code = str(directory[pick])
        return SchoolMatchEntry(
            calpads_name=label,
            status="matched",
            act_code=code,
            nsc_school_name=ref_schools[code],
            suggested_choice=hint,
        )
    return SchoolMatchEntry(calpads_name=label, status="unmatched", suggested_choice=hint)


def validate_crosswalk(
    crosswalk: CrosswalkState,
    calpads_schools: Sequence[str] | set[str],
    reference: AccountReference,
    reference_digest: str,
    *,
    reporting_year: int | None = None,
    deferred: frozenset[str] = frozenset(),
    for_production: bool = True,
) -> tuple[dict[str, Any], tuple[ValidationIssue, ...]]:
    """Validate a ``CrosswalkState`` and return ``(reviewed_config_dict, issues)``."""
    issues: list[ValidationIssue] = []
    if crosswalk.reference_fingerprint != reference_digest:
        issues.append(
            ValidationIssue(
                severity="error",
                code="reference_changed",
                message="Account reference sheet changed. Refresh the school review.",
            )
        )
    schools_map: dict[str, dict[str, str]] = {}
    excluded: dict[str, str] = {}
    used_codes: dict[str, str] = {}
    for label in sorted(calpads_schools):
        entry = crosswalk.schools.get(label)
        if entry is None:
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="missing_school_match",
                    message=f"Select a Clearinghouse school or exclusion for {label}.",
                    column="SchoolName",
                )
            )
            continue
        _validate_school_entry(
            entry,
            crosswalk,
            reference,
            reporting_year,
            deferred,
            for_production,
            schools_map,
            excluded,
            used_codes,
            issues,
        )
    if not any(i.severity == "error" for i in issues) and not schools_map:
        issues.append(
            ValidationIssue(
                severity="error",
                code="no_included_schools",
                message="Keep at least one school included in the submission.",
            )
        )
    reviewed: dict[str, Any] = {
        "account_number": reference["account_number"],
        "organization_name": reference["organization_name"],
        "schools": schools_map,
        "excluded_schools": excluded,
    }
    return reviewed, tuple(issues)


def _validate_school_entry(
    entry: SchoolMatchEntry,
    crosswalk: CrosswalkState,
    reference: AccountReference,
    reporting_year: int | None,
    deferred: frozenset[str],
    for_production: bool,
    schools_map: dict[str, dict[str, str]],
    excluded: dict[str, str],
    used_codes: dict[str, str],
    issues: list[ValidationIssue],
) -> None:
    label = entry.calpads_name
    if entry.status == "excluded":
        if reporting_year is not None and crosswalk.reporting_year not in (None, reporting_year):
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="exclusion_wrong_cycle",
                    message=f"Exclusion for {label} belongs to another reporting cycle.",
                )
            )
        elif not valid_reason(entry.exclusion_reason) or not entry.exclusion_confirmed:
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="incomplete_exclusion",
                    message=f"Provide a reason (1–240 characters) and confirm EXCLUDE for {label}.",
                )
            )
        else:
            excluded[label] = entry.exclusion_reason.strip()
        return
    if label in deferred and not for_production and entry.status in {"unmatched", "flagged"}:
        return
    if entry.status != "matched" or entry.act_code not in reference["schools"]:
        detail = "flagged for review" if entry.status == "flagged" else "needs a Clearinghouse match"
        issues.append(
            ValidationIssue(
                severity="error",
                code="unmatched_school",
                message=f"{label}: {detail}.",
                column="SchoolName",
            )
        )
        return
    if entry.act_code in used_codes:
        other = used_codes[entry.act_code]
        if crosswalk.allow_shared_act_codes:
            issues.append(
                ValidationIssue(
                    severity="warning",
                    code="shared_act_code",
                    message=f"{label} shares ACT code {entry.act_code} with {other}. Confirm NSC supports this.",
                )
            )
        else:
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="duplicate_act_code",
                    message=f"{label} uses the same ACT code ({entry.act_code}) as {other}.",
                )
            )
    used_codes.setdefault(entry.act_code, label)
    schools_map[label] = {"act_code": entry.act_code, "nsc_school_name": reference["schools"][entry.act_code]}


def inspect_inputs(
    report_inputs: InputItem | Sequence[InputItem],
    reference_input: InputItem | None = None,
    supplement_input: InputItem | None = None,
    *,
    expected_year: int | None = None,
    previous_crosswalk: CrosswalkState | None = None,
    allow_shared_act_codes: bool = False,
) -> InspectionResult:
    """Inspect CALPADS exports, an optional NSC reference sheet, and an optional supplement."""
    issues: list[ValidationIssue] = []
    year: int | None = None
    cycle_label = ""
    schools: tuple[str, ...] = ()
    total_rows = 0
    demographics: tuple[str, ...] = ()
    reference: AccountReference | None = None
    ref_digest = ""
    crosswalk: CrosswalkState | None = None
    supplement = Supplement()
    has_supplement = supplement_input is not None

    with _materialize_inputs(report_inputs, reference_input, supplement_input) as (r_paths, ref_path, sup_path):
        if r_paths:
            year, cycle_label, schools, total_rows, demographics = _inspect_reports(r_paths, expected_year, issues)
        if ref_path is not None:
            reference, ref_digest = _inspect_reference(ref_path, issues)
        if sup_path is not None:
            supplement = _inspect_supplement(sup_path, issues)
        if schools and reference is not None:
            crosswalk = build_crosswalk(
                schools,
                reference,
                ref_digest,
                reporting_year=year,
                previous=previous_crosswalk,
                allow_shared_act_codes=allow_shared_act_codes,
            )

    return InspectionResult(
        ok=not any(item.severity == "error" for item in issues),
        reporting_year=year,
        reporting_cycle_label=cycle_label,
        calpads_schools=schools,
        total_calpads_rows=total_rows,
        available_demographics=demographics,
        reference=reference,
        reference_fingerprint=ref_digest,
        crosswalk=crosswalk,
        has_supplement=has_supplement,
        has_date_column=supplement.has_date_column,
        has_ferpa_block_column=supplement.has_block_column,
        has_ferpa_block_values=supplement.has_block_value,
        program_columns=supplement.program_columns,
        skipped_supplement_rows=supplement.skipped_rows,
        issues=tuple(issues),
    )


def _inspect_reports(
    paths: Sequence[Path],
    expected_year: int | None,
    issues: list[ValidationIssue],
) -> tuple[int | None, str, tuple[str, ...], int, tuple[str, ...]]:
    try:
        year = int(infer_reporting_year(paths, expected_year))
        cycle_label = str(completion_year_label(year))
        schools = tuple(sorted(report_schools(paths)))
        total_rows = sum(1 for _ in report_records(paths))
        demographics = tuple(sorted(demographic_headers(paths)))
        return year, cycle_label, schools, total_rows, demographics
    except (ValidationError, OSError, csv.Error, UnicodeError, BadZipFile, ParseError) as exc:
        issues.append(_issue_from_exception(exc, code="calpads_error"))
        return None, "", (), 0, ()


def _inspect_reference(path: Path, issues: list[ValidationIssue]) -> tuple[AccountReference | None, str]:
    try:
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        return read_reference(path), digest
    except (ValidationError, OSError, BadZipFile, ParseError) as exc:
        issues.append(_issue_from_exception(exc, code="reference_error", source=path.name))
        return None, ""


def _inspect_supplement(path: Path, issues: list[ValidationIssue]) -> Supplement:
    try:
        return cast(Supplement, read_supplement(path, quiet=True))
    except (ValidationError, OSError, csv.Error, UnicodeError, BadZipFile, ParseError) as exc:
        issues.append(_issue_from_exception(exc, code="supplement_error", source=path.name))
        return Supplement()


class _BatchDecisionCollector:
    """Non-interactive decision collector used by the headless core engine."""

    def __init__(self, supplement_name: str, saved_decisions: Mapping[str, str]) -> None:
        self.supplement_name = supplement_name
        self.saved_decisions = saved_decisions
        self.pending: dict[str, PendingDecision] = {}
        self.completions: dict[str, str | None] = {}

    def completion(self, code: str, location: tuple[Path, int], diplomas: Mapping[str, str | None]) -> str | None:
        if code in diplomas:
            self.completions[code] = diplomas[code]
            return diplomas[code]
        key = f"completion:{code}"
        saved = self.saved_decisions.get(key)
        if saved is not None and (saved in DIPLOMAS or saved == "exclude"):
            choice = None if saved == "exclude" else saved
            self.completions[code] = choice
            return choice
        if key not in self.pending:
            path, row_number = location
            description = " (Adult Education High School Diploma)" if code == "250" else ""
            options = tuple((d, d) for d in sorted(DIPLOMAS)) + (
                ("exclude", "Exclude graduates with this completion code"),
            )
            self.pending[key] = PendingDecision(
                key=key,
                kind="completion",
                source_file=path.name,
                row=row_number,
                message=(
                    f"Completion code {code}{description} requires a district decision. "
                    "Choose its NSC diploma type or exclude this code for the cycle."
                ),
                options=options,
                completion_code=code,
            )
        return "__PENDING__"

    def date_source(
        self,
        location: tuple[Path, int],
        ssid: str,
        birth_day: date,
        exit_day: date,
        entries: list[tuple[int, str]],
        reason: str,
        *,
        allow_diploma: bool,
    ) -> str:
        path, row_number = location
        evidence = (ssid, birth_day.isoformat(), exit_day.isoformat(), entries)
        key = "date:" + str(fingerprint("v2", path.name, row_number, self.supplement_name, *evidence))
        valid = {"calpads", "supplement"} if allow_diploma else {"calpads"}
        saved = self.saved_decisions.get(key)
        if saved in valid:
            return saved
        if key not in self.pending:
            options: list[tuple[str, str]] = [("calpads", "Use the CALPADS exit date for this graduate")]
            if allow_diploma:
                options.append(("supplement", "Use the confirmed diploma date from the district supplement"))
            rows_tuple = tuple(num for num, _ in entries)
            self.pending[key] = PendingDecision(
                key=key,
                kind="date_out_of_cycle" if allow_diploma else "date_conflict",
                source_file=path.name,
                row=row_number,
                message=reason,
                options=tuple(options),
                supplement_file=self.supplement_name,
                supplement_rows=rows_tuple,
            )
        return "__PENDING__"


def _validate_completion_overrides(overrides: Mapping[str, str | None], issues: list[ValidationIssue]) -> None:
    for code, mapped in overrides.items():
        if not re.fullmatch("[0-9]{3}", code) or not (mapped is None or mapped in DIPLOMAS):
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="invalid_completion_override",
                    message=f"Invalid completion type mapping for code {code}.",
                )
            )


def _row_student_identifier(
    row: Mapping[str, str],
    location: tuple[Path, int],
    policy: str,
    seen_local: dict[str, tuple[Path, int]],
) -> str:
    return str(student_identifier(row, location, policy, seen_local))


def _resolve_row_date(
    dates: Mapping[str, list[tuple[int, str | None, str]]] | None,
    ssid: str,
    exit_day: date,
    birth_day: date,
    send_day: date,
    location: tuple[Path, int],
    collector: _BatchDecisionCollector,
) -> DateSelection | None:
    if dates is None:
        return DateSelection(exit_day, "CALPADS", "Using CALPADS exit dates")
    entries = dates.get(ssid, [])
    readable = {value for _, value, _ in entries if value}
    if not readable:
        statuses = {status for _, _, status in entries}
        status = "SSID missing from district supplement" if not entries else "No readable supplemental diploma date"
        return DateSelection(exit_day, "CALPADS", statuses.pop() if len(statuses) == 1 else status)
    candidates = {value: day(value, "graduation date") for value in readable}
    candidates = {value: award for value, award in candidates.items() if birth_day < award <= send_day}
    if not candidates:
        return DateSelection(exit_day, "CALPADS", "Supplemental date outside birth-to-transmission range")
    dated_rows = [(row, value) for row, value, _ in entries if value in candidates]
    if len(candidates) > 1:
        choice = collector.date_source(
            location,
            ssid,
            birth_day,
            exit_day,
            dated_rows,
            "The supplement lists different diploma dates for this graduate.",
            allow_diploma=False,
        )
        if choice == "__PENDING__":
            return None
        return DateSelection(exit_day, "CALPADS", "Confirmed CALPADS date for conflicting supplemental diploma dates")
    award_day = next(iter(candidates.values()))
    if cycle_for_exit(award_day) == cycle_for_exit(exit_day):
        return DateSelection(award_day, "District supplement", "Compared", award_day)
    choice = collector.date_source(
        location,
        ssid,
        birth_day,
        exit_day,
        dated_rows,
        "The diploma date falls outside this report's completion cycle.",
        allow_diploma=True,
    )
    if choice == "__PENDING__":
        return None
    if choice == "supplement":
        return DateSelection(
            award_day, "District supplement", "Confirmed diploma date outside reporting cycle", award_day
        )
    return DateSelection(exit_day, "CALPADS", "Confirmed CALPADS date for out-of-cycle diploma date", award_day)


def _assemble_detail(
    row: Mapping[str, str],
    location: tuple[Path, int],
    birth_day: date,
    selection: DateSelection,
    diploma: str,
    school: Mapping[str, str],
    supplement: Supplement,
    options: ConversionOptions,
    seen_local: dict[str, tuple[Path, int]],
    notices: set[str],
) -> tuple[list[str], str]:
    assert selection.selected is not None
    grad = selection.selected.strftime("%Y%m%d")
    ssid = row["ssid"]
    flag = "Y" if ssid in supplement.blocked else "N"
    identifier = _row_student_identifier(row, location, options.student_id_policy, seen_local)
    award = {"graduation_date": grad, "diploma_type": diploma, "ferpa_block": flag}
    detail = cast(list[str], graduate_detail(row, location, birth_day, award, school, identifier, notices))
    if options.include_demographics:
        for col, val in demographic_values(
            row, include_disability=options.use_special_education_for_disability, notices=notices
        ).items():
            detail[col] = val
    if not options.use_calpads_exit_dates_only:
        for col, val in supplement.program_fields(ssid).items():
            detail[col] = val
    if given_name_warning(detail):
        from ..saved_file import NAME_NOTICE

        notices.add(NAME_NOTICE)
    return detail, grad[:4]


def _process_single_row(
    location: tuple[Path, int],
    record: Mapping[str, object],
    year: int,
    send_day: date,
    reviewed: Mapping[str, Any],
    diplomas: Mapping[str, str | None],
    deferred: frozenset[str],
    dates: Mapping[str, list[tuple[int, str | None, str]]] | None,
    supplement: Supplement,
    options: ConversionOptions,
    collector: _BatchDecisionCollector,
    seen_ssids: dict[str, tuple[Path, int]],
    seen_local: dict[str, tuple[Path, int]],
    notices: set[str],
    date_sources: set[str],
    fallbacks: set[str],
) -> tuple[list[str] | None, str]:
    row = {key: str(val).strip() if val is not None else "" for key, val in record.items()}
    if row["school"] in deferred:
        return None, ""
    ssid = row["ssid"]
    validate_ssid(ssid, location, "CALPADS file")
    record_unique(ssid, seen_ssids, location, "SSID")
    exit_day = report_date(location, record["exit"], "enrollment exit date")
    if cycle_for_exit(exit_day) != year:
        raise ValidationError(
            f"CALPADS file · {location[0].name}\nRow {location[1]} · "
            "Enrollment exit date is outside the selected CALPADS cycle."
        )
    diploma = collector.completion(completion_code(row, location), location, diplomas)
    if diploma is None:
        return None, ""
    school = reviewed["schools"].get(row["school"])
    if school is None:
        if row["school"] in reviewed["excluded_schools"]:
            return None, ""
        raise ValidationError(
            f"CALPADS file · {location[0].name}\nRow {location[1]} · School Name is missing from the crosswalk."
        )
    birth_day = report_date(location, record["dob"], "birth date")
    selection = _resolve_row_date(dates, ssid, exit_day, birth_day, send_day, location, collector)
    if diploma == "__PENDING__" or selection is None or selection.selected is None:
        return None, ""
    require(
        birth_day < selection.selected <= send_day,
        f"CALPADS file · {location[0].name}\nRow {location[1]} · "
        "Graduation must be after birth and on or before the transmission date.",
    )
    date_sources.add(selection.source)
    if selection.source == "CALPADS" and dates is not None:
        fallbacks.add(selection.status)
    return _assemble_detail(
        row, location, birth_day, selection, diploma, school, supplement, options, seen_local, notices
    )


def _collect_cohort_rows(
    paths: Sequence[Path],
    year: int,
    send_day: date,
    reviewed: Mapping[str, Any],
    diplomas: Mapping[str, str | None],
    deferred: frozenset[str],
    supplement: Supplement,
    supplement_name: str,
    options: ConversionOptions,
    issues: list[ValidationIssue],
    max_issues: int,
) -> tuple[list[list[str]], set[str], _BatchDecisionCollector, int, set[str], set[str], set[str]]:
    collector = _BatchDecisionCollector(supplement_name, options.saved_decisions)
    dates = supplement.dates if supplement.has_date_column and not options.use_calpads_exit_dates_only else None
    details: list[list[str]] = []
    years: set[str] = set()
    seen_ssids: dict[str, tuple[Path, int]] = {}
    seen_local: dict[str, tuple[Path, int]] = {}
    notices: set[str] = set()
    date_sources: set[str] = set()
    fallbacks: set[str] = set()
    total_rows = 0
    for location, record in report_records(paths):
        total_rows += 1
        try:
            detail, grad_year = _process_single_row(
                location,
                record,
                year,
                send_day,
                reviewed,
                diplomas,
                deferred,
                dates,
                supplement,
                options,
                collector,
                seen_ssids,
                seen_local,
                notices,
                date_sources,
                fallbacks,
            )
        except ValidationError as exc:
            issues.append(_issue_from_exception(exc, code="row_error", source=location[0].name))
            if sum(1 for item in issues if item.severity == "error") >= max_issues:
                break
            continue
        if detail is not None:
            details.append(detail)
            years.add(grad_year)
    return details, years, collector, total_rows, notices, date_sources, fallbacks


def _validate_prerequisites(
    options: ConversionOptions,
    r_paths: Sequence[Path],
    ref_path: Path | None,
    sup_path: Path | None,
    crosswalk: CrosswalkState,
    issues: list[ValidationIssue],
) -> tuple[date | None, int | None, AccountReference | None, dict[str, Any] | None, Supplement, frozenset[str]]:
    send_day: date | None = None
    try:
        send_day = day(options.transmission_date, "transmission date")
        require(
            send_day <= date.today(),
            "The file transmission date is in the future. Use today or an earlier date.",
        )
    except ValidationError as exc:
        issues.append(_issue_from_exception(exc, code="invalid_transmission_date"))

    _validate_completion_overrides(options.completion_overrides, issues)
    year: int | None = None
    schools: set[str] = set()
    try:
        year = int(infer_reporting_year(r_paths, options.reporting_year))
        schools = set(report_schools(r_paths))
    except (ValidationError, OSError, csv.Error, UnicodeError, BadZipFile, ParseError) as exc:
        issues.append(_issue_from_exception(exc, code="calpads_error"))

    reference, ref_digest = _inspect_reference(ref_path, issues) if ref_path else (None, "")
    reviewed: dict[str, Any] | None = None
    effective_deferred = frozenset(options.deferred_schools)
    if reference is not None and schools:
        effective_cw = CrosswalkState(
            version=crosswalk.version,
            reference_fingerprint=crosswalk.reference_fingerprint,
            organization_name=crosswalk.organization_name,
            account_number=crosswalk.account_number,
            reporting_year=crosswalk.reporting_year,
            allow_shared_act_codes=crosswalk.allow_shared_act_codes or options.allow_shared_act_codes,
            schools=crosswalk.schools,
        )
        reviewed, cw_issues = validate_crosswalk(
            effective_cw,
            schools,
            reference,
            ref_digest,
            reporting_year=year,
            deferred=effective_deferred,
            for_production=not options.sample_only,
        )
        issues.extend(cw_issues)
        effective_deferred = effective_deferred | frozenset(reviewed["excluded_schools"])

    supplement = _inspect_supplement(sup_path, issues) if sup_path is not None else Supplement()
    return send_day, year, reference, reviewed, supplement, effective_deferred


def _serialize_submission(
    reviewed: dict[str, Any],
    options: ConversionOptions,
    years: set[str],
    details: list[list[str]],
    notices: set[str],
    issues: list[ValidationIssue],
) -> tuple[tuple[tuple[str, ...], ...], str, str]:
    rows = submission(reviewed, options.transmission_date, {min(years), max(years)}, details)
    if options.sample_only:
        rows = graduate_test_sample(rows, reviewed, options.transmission_date)
    text_content = "\r\n".join("\t".join(row) for row in rows) + "\r\n"
    ok_check, check_issues, check_warnings, _ = verify_graduates_text(text_content)
    notices.update(check_warnings)
    if not ok_check:
        issues.extend(check_issues)
        return (), "", ""
    prefix = "TEST_Graduates" if options.sample_only else "Graduates"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return tuple(tuple(row) for row in rows), text_content, f"{prefix}_{stamp}.txt"


def run_conversion(
    report_inputs: InputItem | Sequence[InputItem],
    reference_input: InputItem,
    crosswalk: CrosswalkState,
    options: ConversionOptions,
    *,
    supplement_input: InputItem | None = None,
    max_issues: int = 100,
) -> ConversionResult:
    """Validate inputs, collect pending decisions, and generate an NSC graduates submission."""
    issues: list[ValidationIssue] = []
    with _materialize_inputs(report_inputs, reference_input, supplement_input) as (r_paths, ref_path, sup_path):
        send_day, year, _, reviewed, supplement, deferred = _validate_prerequisites(
            options, r_paths, ref_path, sup_path, crosswalk, issues
        )
        if any(i.severity == "error" for i in issues) or send_day is None or year is None or reviewed is None:
            return ConversionResult(
                ok=False,
                summary=None,
                rows=(),
                text_content="",
                filename_suggestion="",
                pending_decisions=(),
                issues=tuple(issues[:max_issues]),
                warnings=(),
            )

        diplomas: dict[str, str | None] = {**DEFAULT_DIPLOMAS, **options.completion_overrides}
        sup_name = sup_path.name if sup_path is not None else ""
        details, years, collector, total_rows, notices, date_sources, fallbacks = _collect_cohort_rows(
            r_paths, year, send_day, reviewed, diplomas, deferred, supplement, sup_name, options, issues, max_issues
        )
        demographics = tuple(sorted(demographic_headers(r_paths)))

        if not options.sample_only and not supplement.has_block_column and not options.confirm_no_ferpa_blocks:
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="ferpa_confirmation_required",
                    message=(
                        "The full file will use N (no known block or unknown) for every graduate because no "
                        "FERPABlock column was provided. Confirm that the district has no known blocks."
                    ),
                )
            )
        if not details and not collector.pending and not any(i.severity == "error" for i in issues):
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="no_graduates",
                    message="No graduates remain after applying school and completion decisions.",
                )
            )
        if len(details) > 250000:
            issues.append(
                ValidationIssue(
                    severity="error",
                    code="cohort_too_large",
                    message="The cohort exceeds the full file limit of 250,000 graduates.",
                )
            )

        summary = CohortSummary(
            reporting_year=year,
            reporting_cycle_label=str(completion_year_label(year)),
            total_calpads_rows=total_rows,
            eligible_graduates=len(details),
            included_campuses=len(reviewed["schools"]),
            excluded_campuses=tuple(sorted(reviewed["excluded_schools"])),
            available_demographics=demographics,
            date_sources=tuple(sorted(date_sources)),
            fallback_reasons=tuple(sorted(fallbacks)),
            skipped_supplement_rows=supplement.skipped_rows,
            has_ferpa_block_column=supplement.has_block_column,
            has_ferpa_block_values=supplement.has_block_value,
        )

        has_errors = any(item.severity == "error" for item in issues)
        if has_errors or collector.pending:
            return ConversionResult(
                ok=False,
                summary=summary,
                rows=(),
                text_content="",
                filename_suggestion="",
                pending_decisions=tuple(collector.pending.values()),
                issues=tuple(issues[:max_issues]),
                warnings=tuple(sorted(notices)),
            )

        rows_tuple, text_content, filename = _serialize_submission(reviewed, options, years, details, notices, issues)
        ok = not any(item.severity == "error" for item in issues)
        return ConversionResult(
            ok=ok,
            summary=summary,
            rows=rows_tuple,
            text_content=text_content,
            filename_suggestion=filename,
            pending_decisions=(),
            issues=tuple(issues[:max_issues]),
            warnings=tuple(sorted(notices)),
        )


def _check_detail_row(
    row: list[str],
    line: int,
    sent: date,
    period: list[str],
    warnings: set[str],
) -> None:
    require(len(row) == 28 and row[0] == "PD3", f"Row {line} needs a 28-field PD3 detail record.")
    for col, valid_values in ALLOWED.items():
        require(row[col] in valid_values, f"Row {line} · Check column {column_label(col)}.")
    for pos, pattern in PATTERNS.items():
        require(re.fullmatch(pattern, row[pos]), f"Row {line} · Check column {column_label(pos)}.")
    for pos in ASSESSMENTS:
        require(row[pos] in {"", "1", "2", "3"}, f"Row {line} · Check column {column_label(pos)}.")
    for name_col in (DetailColumn.FIRST_NAME, DetailColumn.MIDDLE_NAME, DetailColumn.LAST_NAME):
        if row[name_col]:
            require(re.search("[A-Za-z]", row[name_col]), f"Row {line} · Check column {column_label(name_col)}.")
    if given_name_warning(row):
        from ..saved_file import NAME_NOTICE

        warnings.add(NAME_NOTICE)
    school = row[DetailColumn.HIGH_SCHOOL_NAME]
    try:
        registered_name(school)
    except ValidationError:
        raise ValidationError(f"Row {line} · Check the school name in N.") from None
    if len(school) > 50:
        warnings.add(SCHOOL_NOTICE)
    code = row[DetailColumn.PROGRAM_CODE]
    require(not code or (valid_program_code(code) and code.casefold() != "n/a"), f"Row {line} · Check program code AA.")
    birth = day(row[DetailColumn.BIRTH_DATE], f"birth date (row {line}, I)")
    award = day(row[DetailColumn.GRADUATION_DATE], f"diploma date (row {line}, L)")
    require(birth < award <= sent, f"Row {line} · Check birth, diploma and transmission date order.")
    year = row[DetailColumn.GRADUATION_DATE][:4]
    require(period[0] <= year <= period[-1], f"Row {line} · Diploma date falls outside the header period.")


def verify_graduates_text(
    content: str | bytes | Path,
    *,
    max_issues: int = 100,
) -> tuple[bool, tuple[ValidationIssue, ...], tuple[str, ...], int]:
    """Validate an NSC graduates text payload and collect all layout errors and warnings."""
    issues: list[ValidationIssue] = []
    warnings: set[str] = set()
    try:
        text = _decode_graduates_input(content)
    except (OSError, UnicodeError, ValidationError) as exc:
        return False, (_issue_from_exception(exc, code="decode_error"),), (), 0
    lines = text.splitlines()
    if not lines:
        return False, (ValidationIssue("error", "empty_file", "The file is empty."),), (), 0
    try:
        sent, period = header_values(lines[0].split("\t"))
    except ValidationError as exc:
        issues.append(ValidationIssue("error", "header_error", str(exc), row=1))
        return False, tuple(issues), (), 0
    trailer_seen, graduate_count = _scan_detail_lines(lines[1:], sent, period, warnings, issues, max_issues)
    if not trailer_seen and len(issues) < max_issues:
        issues.append(ValidationIssue("error", "missing_trailer", "The file is missing its final PT3 trailer."))
    return not issues, tuple(issues), tuple(sorted(warnings)), graduate_count


def _decode_graduates_input(content: str | bytes | Path) -> str:
    if isinstance(content, Path):
        require(content.suffix.lower() == ".txt", "Choose a graduates .txt file.")
        return content.read_bytes().decode("utf-8")
    if isinstance(content, bytes):
        return content.decode("utf-8")
    return content


def _scan_detail_lines(
    body_lines: Sequence[str],
    sent: date,
    period: list[str],
    warnings: set[str],
    issues: list[ValidationIssue],
    max_issues: int,
) -> tuple[bool, int]:
    trailer_seen = False
    graduate_count = 0
    for line_num, raw in enumerate(body_lines, 2):
        if len(issues) >= max_issues:
            break
        if trailer_seen:
            issues.append(
                ValidationIssue(
                    "error",
                    "after_trailer",
                    "Row follows the PT3 trailer. The trailer must be last.",
                    row=line_num,
                )
            )
            continue
        row = raw.split("\t")
        if row[0] == "PT3":
            if line_num < 3:
                issues.append(
                    ValidationIssue(
                        "error",
                        "empty_cohort",
                        "The file needs at least one PD3 detail record.",
                        row=line_num,
                    )
                )
            elif row != ["PT3", str(line_num)]:
                issues.append(
                    ValidationIssue(
                        "error",
                        "trailer_count",
                        f"Row {line_num} · PT3 must count every row, including PH3 and PT3.",
                        row=line_num,
                    )
                )
            trailer_seen = True
            continue
        graduate_count += 1
        if line_num > 250001:
            issues.append(
                ValidationIssue(
                    "error",
                    "too_many_rows",
                    "The file exceeds the limit of 250,000 graduates.",
                    row=line_num,
                )
            )
            continue
        try:
            _check_detail_row(row, line_num, sent, period, warnings)
        except ValidationError as exc:
            issues.append(ValidationIssue("error", "detail_error", str(exc), row=line_num))
    return trailer_seen, graduate_count
