"""
models.py - Part 1 of 2
Smart File & Document Cleaner (Typed Data Models for All 10 Pipeline Stages)

Covers:
- Input file & pasted text descriptors
- Raw extracted records with source file & source row tracking
- Validation rule findings & flagged items ("Why It Was Flagged")
- Routing outcomes ("Clean & Ready" vs. "Needs Checking")
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional


def _utc_now_iso() -> str:
    """Return current UTC timestamp in ISO-8601 format."""
    return datetime.now(timezone.utc).isoformat()


# ---------------------------------------------------------------------------
# 1. Input & Workspace Models (Stages A & B)
# ---------------------------------------------------------------------------

@dataclass
class InputSourceItem:
    """Represents one uploaded file or pasted text block before/after copying."""

    source_id: str
    source_name: str
    source_kind: str  # "file" | "pasted_text"
    extension: str = ""
    size_bytes: int = 0
    saved_copy_path: Optional[str] = None
    is_readable: bool = True
    error_reason: str = ""


@dataclass
class BatchWorkspace:
    """Represents a single isolated batch folder created in Stage A."""

    batch_id: str
    root_dir: str
    originals_dir: str
    working_dir: str
    outputs_dir: str
    created_at: str = field(default_factory=_utc_now_iso)
    cancelled: bool = False


# ---------------------------------------------------------------------------
# 2. Extracted, Normalized & Validation Models (Stages C, D, E & F)
# ---------------------------------------------------------------------------

@dataclass
class ExtractedRecord:
    """Represents one row or text line read from a source before rule checks."""

    record_id: str
    source_file: str
    source_row: str
    raw_fields: Dict[str, Any] = field(default_factory=dict)
    canonical_fields: Dict[str, str] = field(default_factory=dict)
    low_confidence: bool = False
    extraction_notes: List[str] = field(default_factory=list)


@dataclass
class ValidationFinding:
    """Represents a single plain-English rule check result on a record."""

    rule_code: str
    plain_reason: str
    severity: str = "problem"  # "problem" | "warning"
    field_name: str = ""


@dataclass
class EvaluatedRecord:
    """Represents a record after Stage D normalization and Stages E-F split."""

    record_id: str
    source_file: str
    source_row: str
    bucket: str  # "clean_ready" | "needs_checking"
    data: Dict[str, str] = field(default_factory=dict)
    findings: List[ValidationFinding] = field(default_factory=list)
    why_flagged: str = ""

    def compute_why_flagged(self) -> str:
        """Join unique plain-English reasons into a single readable string."""
        unique_reasons: List[str] = []
        for f in self.findings:
            reason = (f.plain_reason or "").strip()
            if reason and reason not in unique_reasons:
                unique_reasons.append(reason)
        self.why_flagged = " | ".join(unique_reasons)
        return self.why_flagged

  

# ---------------------------------------------------------------------------
# 3. Routing, Activity Log, Exports & Summary Models (Stages G - J)
# ---------------------------------------------------------------------------

@dataclass
class ActivityLogEntry:
    """Represents one sanitized event recorded during pipeline execution."""

    timestamp: str
    stage: str
    message: str
    level: str = "info"  # "info" | "warning" | "error"
    details: Dict[str, Any] = field(default_factory=dict)


@dataclass
class RoutingOutcome:
    """Represents Stage G routing decisions and plain-English next steps."""

    clean_destination: str = "clean_ready_spreadsheet"
    problem_destination: str = "needs_checking_queue"
    clean_items_routed: int = 0
    problem_items_held: int = 0
    requires_human_review: bool = True
    plain_english_notes: List[str] = field(default_factory=list)


@dataclass
class ExportedFileBundle:
    """Holds file paths and counts for all generated batch outputs (Stage H)."""

    clean_xlsx_path: str = ""
    clean_csv_path: str = ""
    problem_xlsx_path: str = ""
    problem_csv_path: str = ""
    summary_txt_path: str = ""
    activity_json_path: str = ""
    created_files: List[str] = field(default_factory=list)

    @property
    def files_created_count(self) -> int:
        return len(self.created_files)


@dataclass
class BatchSummary:
    """Top-level counts and findings shown on Screen 3 & in the summary report."""

    batch_id: str
    preset: str
    total_checked: int = 0
    clean_count: int = 0
    problem_count: int = 0
    files_created_count: int = 0
    stopped_early: bool = False
    started_at: str = field(default_factory=_utc_now_iso)
    finished_at: str = ""
    reason_counts: Dict[str, int] = field(default_factory=dict)
    top_reasons: List[Dict[str, Any]] = field(default_factory=list)
    routing_notes: List[str] = field(default_factory=list)

    def refresh_top_reasons(self, limit: int = 5) -> List[Dict[str, Any]]:
        """Sort reason_counts descending and cache the top plain-English reasons."""
        sorted_items = sorted(
            self.reason_counts.items(),
            key=lambda pair: (-int(pair[1]), str(pair[0])),
        )
        self.top_reasons = [
            {"reason": reason, "count": int(count)}
            for reason, count in sorted_items[:limit]
        ]
        return self.top_reasons


@dataclass
class PipelineRunResult:
    """Full result object returned at the end of a batch run."""

    workspace: Optional[BatchWorkspace] = None
    summary: Optional[BatchSummary] = None
    routing: Optional[RoutingOutcome] = None
    exports: Optional[ExportedFileBundle] = None
    clean_rows: List[Dict[str, str]] = field(default_factory=list)
    problem_rows: List[Dict[str, str]] = field(default_factory=list)
    activity_log: List[ActivityLogEntry] = field(default_factory=list)
    error_message: str = ""

    def to_summary_dict(self) -> Dict[str, Any]:
        """Serialize summary and export metadata safely for inspection/logging."""
        return {
            "batch_id": self.summary.batch_id if self.summary else "",
            "preset": self.summary.preset if self.summary else "",
            "total_checked": self.summary.total_checked if self.summary else 0,
            "clean_count": self.summary.clean_count if self.summary else 0,
            "problem_count": self.summary.problem_count if self.summary else 0,
            "files_created_count": self.exports.files_created_count if self.exports else 0,
            "stopped_early": self.summary.stopped_early if self.summary else False,
            "finished_at": self.summary.finished_at if self.summary else "",
            "error_message": self.error_message,
        }
