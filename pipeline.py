"""
pipeline.py
Smart File & Document Cleaner (End-to-End Orchestrator — Stages A through J)

Covers:
- Running Stages A through J in deterministic order with progress callbacks
- Respecting "Stop Now" cancellation cleanly and keeping partial checked results
- Applying final Stage J secret/credential scrubbing before UI display & export
"""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from batch_manager import BatchManager, cleanup_stale_batches
from config import DEFAULT_SETTINGS, PIPELINE_STAGES, get_preset_ruleset
from exporters import ResultExporter
from extractor import RecordExtractor
from file_loader import FileLoader
from models import BatchRunResult, BatchWorkspace, InputSourceItem, PipelineStageStatus
from router import ActionRouter
from security_sanitizer import audit_and_scrub_outputs, scrub_text
from validator import RecordValidator


StageCallback = Optional[Callable[[str, str, int, int], None]]


def _utc_now_iso() -> str:
    """Return current UTC timestamp in ISO-8601 format."""
    return datetime.now(timezone.utc).isoformat()


def _initial_stage_statuses() -> List[PipelineStageStatus]:
    """Create initial stage status objects for all defined pipeline stages."""
    return [
        PipelineStageStatus(
            stage_id=st.stage_id,
            title=st.title,
            plain_description=st.plain_description,
            state="pending",
            detail="",
        )
        for st in PIPELINE_STAGES
    ]


def _set_stage_state(
    stages: List[PipelineStageStatus],
    stage_id: str,
    state: str,
    detail: str = "",
) -> None:
    """Update a single stage's status inside stages list."""
    for st in stages:
        if st.stage_id == stage_id:
            st.state = state
            st.detail = scrub_text(detail)
            break


class SmartCleanerPipeline:
    """End-to-end runner executing Stages A..J safely for Streamlit & batch runs."""

    def __init__(self, base_root: Optional[Path] = None) -> None:
        self.base_root = Path(base_root) if base_root else DEFAULT_SETTINGS.base_batch_root
        self.batch_manager = BatchManager(base_root=self.base_root)

    def request_stop(self) -> None:
        """Signal an active run to stop after finishing the current item safely."""
        self.batch_manager.request_cancel()

    def is_stopped(self) -> bool:
        """Check whether stop/cancellation was requested."""
        return self.batch_manager.is_cancelled()

    def prepare_batch(
        self,
        uploaded_files: Optional[List[Any]] = None,
        pasted_text: Optional[str] = None,
        custom_batch_id: Optional[str] = None,
    ) -> BatchWorkspace:
        """Create a fresh isolated batch folder and save read-only input copies."""
        cleanup_stale_batches(base_root=self.base_root, keep_latest=DEFAULT_SETTINGS.keep_latest_batches)
        workspace = self.batch_manager.create_workspace(custom_batch_id=custom_batch_id)
        self.batch_manager.save_uploaded_files(uploaded_files)
        self.batch_manager.save_pasted_text(pasted_text)
        return workspace

    def run(
        self,
        preset_name: str = "General Records",
        check_amounts: bool = True,
        check_dates: bool = True,
        check_contacts: bool = True,
        flag_duplicates: bool = True,
        uploaded_files: Optional[List[Any]] = None,
        pasted_text: Optional[str] = None,
        existing_workspace: Optional[BatchWorkspace] = None,
        existing_sources: Optional[List[InputSourceItem]] = None,
        on_progress: StageCallback = None,
    ) -> BatchRunResult:
        """Run Stages A..J and return a complete BatchRunResult."""
        started_at = _utc_now_iso()
        ruleset = get_preset_ruleset(preset_name)
        stage_statuses = _initial_stage_statuses()
        total_stages = len(stage_statuses)

        def _notify(stage_id: str, msg: str, step_idx: int) -> None:
            if on_progress:
                try:
                    on_progress(stage_id, scrub_text(msg), step_idx, total_stages)
                except Exception:
                    pass

        # Stage A: Safe Batch Folder
        _set_stage_state(stage_statuses, "A", "running", "Creating safe batch folder...")
        _notify("A", "Stage A: Creating safe batch folder...", 1)

        if existing_workspace is not None:
            self.batch_manager.workspace = existing_workspace
            if existing_sources is not None:
                self.batch_manager.sources = list(existing_sources)
        else:
            self.prepare_batch(uploaded_files=uploaded_files, pasted_text=pasted_text)

        assert self.batch_manager.workspace is not None
        workspace = self.batch_manager.workspace
        sources = list(self.batch_manager.sources)

        _set_stage_state(
            stage_statuses,
            "A",
            "done",
            f"Batch {workspace.batch_id} ready ({len(sources)} source(s)).",
        )
        self.batch_manager.log_event(
            stage="Stage A",
            message=f"Stage A complete for {workspace.batch_id} using preset '{ruleset.name}'.",
            details={"sources": len(sources), "preset": ruleset.name},
        )

        # Stage B: Load Files & Text
        _set_stage_state(stage_statuses, "B", "running", "Reading files and pasted text...")
        _notify("B", "Stage B: Reading files and pasted text...", 2)

        loader = FileLoader()
        valid_payloads, failed_payloads = loader.load_all(
            sources=sources,
            cancel_callback=self.is_stopped,
        )
        failed_pairs = [
            (p.source_name, p.error_reason or "Could not read file cleanly.")
            for p in failed_payloads
        ]
        load_warnings: List[str] = []
        for p in valid_payloads:
            load_warnings.extend(p.warnings or [])

        _set_stage_state(
            stage_statuses,
            "B",
            "done",
            f"Loaded {len(valid_payloads)} readable source(s); {len(failed_pairs)} flagged.",
        )
        self.batch_manager.log_event(
            stage="Stage B",
            message="Stage B complete: loaded readable sources and isolated unreadable ones.",
            details={"readable": len(valid_payloads), "unreadable": len(failed_pairs)},
        )

        # Stage C & D: Read & Organize (Extract + Normalize)
        _set_stage_state(stage_statuses, "C", "running", "Extracting fields and cleaning text...")
        _notify("C", "Stage C: Extracting structured fields from rows and text...", 3)

        extractor = RecordExtractor()
        extracted_records = extractor.extract_all(
            payloads=valid_payloads,
            cancel_callback=self.is_stopped,
        )

        _set_stage_state(
            stage_statuses,
            "C",
            "done",
            f"Extracted {len(extracted_records)} candidate item(s).",
        )
        _set_stage_state(stage_statuses, "D", "running", "Standardizing spacing, formats & dates...")
        _notify("D", "Stage D: Standardizing spacing, emails, amounts, and dates...", 4)

        from normalizer import RecordNormalizer

        normalizer = RecordNormalizer()
        normalizer.normalize_all(
            records=extracted_records,
            cancel_callback=self.is_stopped,
        )

        _set_stage_state(
            stage_statuses,
            "D",
            "done",
            f"Normalized {len(extracted_records)} item(s) without inventing values.",
        )

        # Stage E: Check Rules
        _set_stage_state(stage_statuses, "E", "running", f"Checking {ruleset.name} rules...")
        _notify("E", f"Stage E: Checking {ruleset.name} rules...", 5)

        validator = RecordValidator(
            preset_name=ruleset.name,
            check_amounts=check_amounts,
            check_dates=check_dates,
            check_contacts=check_contacts,
            flag_duplicates=flag_duplicates,
        )
        clean_rows, problem_rows, reason_counts = validator.evaluate_all(
            records=extracted_records,
            failed_sources=failed_pairs,
            cancel_callback=self.is_stopped,
        )

        _set_stage_state(stage_statuses, "E", "done", "Rule checks finished.")

        # Stage F: Separate Problems
        _set_stage_state(
            stage_statuses,
            "F",
            "running",
            "Separating Clean & Ready from Needs Checking...",
        )
        _notify("F", "Stage F: Separating Clean & Ready from Needs Checking...", 6)

        _set_stage_state(
            stage_statuses,
            "F",
            "done",
            f"{len(clean_rows)} Clean & Ready · {len(problem_rows)} Needs Checking.",
        )

        # Stage G: What Happens Next
        _set_stage_state(stage_statuses, "G", "running", "Preparing plain-English next steps...")
        _notify("G", "Stage G: Preparing plain-English next steps...", 7)

        stopped_early = self.is_stopped()
        router = ActionRouter(preset_name=ruleset.name)
        routing_outcome = router.route_batch(
            clean_count=len(clean_rows),
            problem_count=len(problem_rows),
            stopped_early=stopped_early,
            reason_counts=reason_counts,
        )

        _set_stage_state(stage_statuses, "G", "done", "Next steps ready.")

        # Stage J (Pre-Export Safety Scrub) + Stage H (Export Clean Results)
        _set_stage_state(stage_statuses, "J", "running", "Running final safety & secret check...")
        _notify("J", "Stage J: Scrubbing any secrets or sensitive codes before export...", 10)

        raw_logs = self.batch_manager.get_activity_log_dicts()
        clean_rows, problem_rows, scrubbed_notes, scrubbed_logs, redactions_applied = (
            audit_and_scrub_outputs(
                clean_rows=clean_rows,
                problem_rows=problem_rows,
                routing_notes=routing_outcome.plain_english_notes,
                activity_log=raw_logs,
            )
        )
        routing_outcome.plain_english_notes = scrubbed_notes

        _set_stage_state(
            stage_statuses,
            "J",
            "done",
            f"Final safety check complete ({redactions_applied} redaction(s) applied).",
        )

        _set_stage_state(stage_statuses, "H", "running", "Creating CSV, XLSX & summary files...")
        _notify("H", "Stage H: Creating clean CSV, XLSX, summary, and activity log...", 8)

        exporter = ResultExporter(outputs_dir=Path(workspace.outputs_dir))
        export_bundle = exporter.export_batch(
            batch_id=workspace.batch_id,
            preset_name=ruleset.name,
            total_sources=len(sources),
            clean_rows=clean_rows,
            problem_rows=problem_rows,
            routing_notes=routing_outcome.plain_english_notes,
            reason_counts=reason_counts,
            activity_log=scrubbed_logs,
            redactions_applied=redactions_applied,
            stopped_early=stopped_early,
        )

        _set_stage_state(stage_statuses, "H", "done", "Download files ready.")

        # Stage I: Batch Summary & Activity Log
        _set_stage_state(stage_statuses, "I", "running", "Finalizing batch summary & activity log...")
        _notify("I", "Stage I: Finalizing batch summary and activity log...", 9)

        final_logs = self.batch_manager.get_activity_log_dicts()
        _, _, _, final_scrubbed_logs, extra_redactions = audit_and_scrub_outputs(
            clean_rows=[],
            problem_rows=[],
            routing_notes=[],
            activity_log=final_logs,
        )
        redactions_applied += extra_redactions

        _set_stage_state(stage_statuses, "I", "done", "Summary & log complete.")

        completed_at = _utc_now_iso()
        return BatchRunResult(
            batch_id=workspace.batch_id,
            preset_name=ruleset.name,
            started_at=started_at,
            completed_at=completed_at,
            stopped_early=stopped_early,
            total_sources=len(sources),
            clean_rows=clean_rows,
            problem_rows=problem_rows,
            reason_counts=reason_counts,
            routing=routing_outcome,
            exports=export_bundle,
            stages=stage_statuses,
            activity_log=final_scrubbed_logs,
            warnings=load_warnings,
            redactions_applied=redactions_applied,
        )
