from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any, Literal

from ..reference_sheet import AccountReference

IssueSeverity = Literal["error", "warning"]
SchoolMatchStatus = Literal["matched", "excluded", "flagged", "unmatched"]
DecisionKind = Literal["completion", "date_conflict", "date_out_of_cycle"]
StudentIdPolicy = Literal["local", "ssid", "blank"]


@dataclass(frozen=True)
class NamedBytes:
    """In-memory named input file payload."""

    name: str
    data: bytes


@dataclass(frozen=True)
class ValidationIssue:
    """Structured, privacy-safe validation error or warning."""

    severity: IssueSeverity
    code: str
    message: str
    source: str = ""
    row: int | None = None
    column: str = ""

    def to_dict(self) -> dict[str, Any]:
        """Serialize issue to a JSON-compatible dictionary."""
        return {
            "severity": self.severity,
            "code": self.code,
            "message": self.message,
            "source": self.source,
            "row": self.row,
            "column": self.column,
        }


@dataclass(frozen=True)
class SchoolMatchEntry:
    """Crosswalk selection for one CALPADS campus."""

    calpads_name: str
    status: SchoolMatchStatus
    act_code: str = ""
    nsc_school_name: str = ""
    suggested_choice: str = ""
    exclusion_reason: str = ""
    exclusion_confirmed: bool = False

    def to_dict(self) -> dict[str, Any]:
        """Serialize entry to a JSON-compatible dictionary."""
        return {
            "calpads_name": self.calpads_name,
            "status": self.status,
            "act_code": self.act_code,
            "nsc_school_name": self.nsc_school_name,
            "suggested_choice": self.suggested_choice,
            "exclusion_reason": self.exclusion_reason,
            "exclusion_confirmed": self.exclusion_confirmed,
        }

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> SchoolMatchEntry:
        """Deserialize a school match entry from a dictionary."""
        status_map: dict[str, SchoolMatchStatus] = {
            "matched": "matched",
            "excluded": "excluded",
            "flagged": "flagged",
            "unmatched": "unmatched",
        }
        status = status_map.get(str(payload.get("status", "unmatched")), "unmatched")
        return cls(
            calpads_name=str(payload.get("calpads_name", "")),
            status=status,
            act_code=str(payload.get("act_code", "")),
            nsc_school_name=str(payload.get("nsc_school_name", "")),
            suggested_choice=str(payload.get("suggested_choice", "")),
            exclusion_reason=str(payload.get("exclusion_reason", "")),
            exclusion_confirmed=bool(payload.get("exclusion_confirmed", False)),
        )


@dataclass(frozen=True)
class CrosswalkState:
    """Canonical JSON-serializable school crosswalk state."""

    reference_fingerprint: str
    organization_name: str
    account_number: str
    reporting_year: int | None
    schools: dict[str, SchoolMatchEntry]
    allow_shared_act_codes: bool = False
    version: int = 1

    def to_dict(self) -> dict[str, Any]:
        """Serialize crosswalk state to a JSON-compatible dictionary."""
        return {
            "version": self.version,
            "reference_fingerprint": self.reference_fingerprint,
            "organization_name": self.organization_name,
            "account_number": self.account_number,
            "reporting_year": self.reporting_year,
            "allow_shared_act_codes": self.allow_shared_act_codes,
            "schools": {name: entry.to_dict() for name, entry in sorted(self.schools.items())},
        }

    def to_json(self) -> str:
        """Serialize crosswalk state as formatted JSON."""
        return json.dumps(self.to_dict(), indent=2, sort_keys=True) + "\n"

    @classmethod
    def from_dict(cls, payload: dict[str, Any]) -> CrosswalkState:
        """Deserialize crosswalk state from a dictionary."""
        raw_schools = payload.get("schools", {})
        schools: dict[str, SchoolMatchEntry] = {}
        if isinstance(raw_schools, dict):
            for key, value in raw_schools.items():
                if isinstance(value, dict):
                    entry = SchoolMatchEntry.from_dict({"calpads_name": key, **value})
                    schools[str(key)] = entry
        raw_year = payload.get("reporting_year")
        reporting_year = int(raw_year) if isinstance(raw_year, int) else None
        raw_version = payload.get("version", 1)
        version = int(raw_version) if isinstance(raw_version, int) else 1
        return cls(
            version=version,
            reference_fingerprint=str(payload.get("reference_fingerprint", "")),
            organization_name=str(payload.get("organization_name", "")),
            account_number=str(payload.get("account_number", "")),
            reporting_year=reporting_year,
            allow_shared_act_codes=bool(payload.get("allow_shared_act_codes", False)),
            schools=schools,
        )

    @classmethod
    def from_json(cls, text: str) -> CrosswalkState:
        """Deserialize crosswalk state from JSON text."""
        data = json.loads(text)
        if not isinstance(data, dict):
            raise ValueError("Crosswalk JSON must be an object.")
        return cls.from_dict(data)


@dataclass(frozen=True)
class PendingDecision:
    """District decision required before generating the NSC graduates file."""

    key: str
    kind: DecisionKind
    source_file: str
    row: int
    message: str
    options: tuple[tuple[str, str], ...]
    completion_code: str = ""
    supplement_file: str = ""
    supplement_rows: tuple[int, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        """Serialize pending decision to a JSON-compatible dictionary."""
        return {
            "key": self.key,
            "kind": self.kind,
            "source_file": self.source_file,
            "row": self.row,
            "message": self.message,
            "options": [{"value": value, "label": label} for value, label in self.options],
            "completion_code": self.completion_code,
            "supplement_file": self.supplement_file,
            "supplement_rows": list(self.supplement_rows),
        }


@dataclass(frozen=True)
class ConversionOptions:
    """Configuration for a headless CALPADS-to-NSC conversion run."""

    transmission_date: str
    student_id_policy: StudentIdPolicy = "local"
    include_demographics: bool = True
    use_special_education_for_disability: bool = False
    use_calpads_exit_dates_only: bool = False
    confirm_no_ferpa_blocks: bool = False
    allow_shared_act_codes: bool = False
    completion_overrides: dict[str, str | None] = field(default_factory=dict)
    saved_decisions: dict[str, str] = field(default_factory=dict)
    deferred_schools: frozenset[str] = field(default_factory=frozenset)
    reporting_year: int | None = None
    sample_only: bool = False


@dataclass(frozen=True)
class CohortSummary:
    """Privacy-safe cohort counts and metadata for a conversion run."""

    reporting_year: int
    reporting_cycle_label: str
    total_calpads_rows: int
    eligible_graduates: int
    included_campuses: int
    excluded_campuses: tuple[str, ...]
    available_demographics: tuple[str, ...]
    date_sources: tuple[str, ...]
    fallback_reasons: tuple[str, ...]
    skipped_supplement_rows: int
    has_ferpa_block_column: bool
    has_ferpa_block_values: bool

    def to_dict(self) -> dict[str, Any]:
        """Serialize cohort summary to a JSON-compatible dictionary."""
        return {
            "reporting_year": self.reporting_year,
            "reporting_cycle_label": self.reporting_cycle_label,
            "total_calpads_rows": self.total_calpads_rows,
            "eligible_graduates": self.eligible_graduates,
            "included_campuses": self.included_campuses,
            "excluded_campuses": list(self.excluded_campuses),
            "available_demographics": list(self.available_demographics),
            "date_sources": list(self.date_sources),
            "fallback_reasons": list(self.fallback_reasons),
            "skipped_supplement_rows": self.skipped_supplement_rows,
            "has_ferpa_block_column": self.has_ferpa_block_column,
            "has_ferpa_block_values": self.has_ferpa_block_values,
        }


@dataclass(frozen=True)
class InspectionResult:
    """Result of inspecting uploaded CALPADS, reference, and supplement inputs."""

    ok: bool
    reporting_year: int | None
    reporting_cycle_label: str
    calpads_schools: tuple[str, ...]
    total_calpads_rows: int
    available_demographics: tuple[str, ...]
    reference: AccountReference | None
    reference_fingerprint: str
    crosswalk: CrosswalkState | None
    has_supplement: bool
    has_date_column: bool
    has_ferpa_block_column: bool
    has_ferpa_block_values: bool
    program_columns: tuple[str, ...]
    skipped_supplement_rows: int
    issues: tuple[ValidationIssue, ...]

    def to_dict(self) -> dict[str, Any]:
        """Serialize inspection result to a JSON-compatible dictionary."""
        return {
            "ok": self.ok,
            "reporting_year": self.reporting_year,
            "reporting_cycle_label": self.reporting_cycle_label,
            "calpads_schools": list(self.calpads_schools),
            "total_calpads_rows": self.total_calpads_rows,
            "available_demographics": list(self.available_demographics),
            "reference": dict(self.reference) if self.reference else None,
            "reference_fingerprint": self.reference_fingerprint,
            "crosswalk": self.crosswalk.to_dict() if self.crosswalk else None,
            "has_supplement": self.has_supplement,
            "has_date_column": self.has_date_column,
            "has_ferpa_block_column": self.has_ferpa_block_column,
            "has_ferpa_block_values": self.has_ferpa_block_values,
            "program_columns": list(self.program_columns),
            "skipped_supplement_rows": self.skipped_supplement_rows,
            "issues": [issue.to_dict() for issue in self.issues],
        }


@dataclass(frozen=True)
class ConversionResult:
    """Complete result of validating or generating an NSC graduates submission."""

    ok: bool
    summary: CohortSummary | None
    rows: tuple[tuple[str, ...], ...]
    text_content: str
    filename_suggestion: str
    pending_decisions: tuple[PendingDecision, ...]
    issues: tuple[ValidationIssue, ...]
    warnings: tuple[str, ...]

    def to_dict(self, *, include_text: bool = False) -> dict[str, Any]:
        """Serialize conversion result to a JSON-compatible dictionary."""
        payload: dict[str, Any] = {
            "ok": self.ok,
            "summary": self.summary.to_dict() if self.summary else None,
            "filename_suggestion": self.filename_suggestion,
            "pending_decisions": [decision.to_dict() for decision in self.pending_decisions],
            "issues": [issue.to_dict() for issue in self.issues],
            "warnings": list(self.warnings),
            "record_count": max(0, len(self.rows) - 2) if self.rows else 0,
        }
        if include_text:
            payload["text_content"] = self.text_content
        return payload
