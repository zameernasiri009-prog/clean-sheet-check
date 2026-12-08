"""
batch_manager.py - Part 1 of 2
Smart File & Document Cleaner (Batch Workspace, Original Protection & Stop Control)

Covers:
- Generating unique batch IDs (batch_YYYYMMDD_HHMMSS)
- Creating isolated batch folders (originals, working, outputs)
- Saving read-only copies of uploaded files without touching original data
- Saving pasted text safely inside the batch workspace
"""

from __future__ import annotations

import os
import shutil
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, List, Optional, Tuple

from config import DEFAULT_SETTINGS
from models import ActivityLogEntry, BatchWorkspace, InputSourceItem
from security_sanitizer import sanitize_filename, scrub_text


def _utc_now_iso() -> str:
    """Return current UTC timestamp in ISO-8601 format."""
    return datetime.now(timezone.utc).isoformat()


def generate_batch_id(now: Optional[datetime] = None) -> str:
    """Create a unique date/time batch code such as batch_20261208_153300."""
    dt = now or datetime.now()
    ms_part = f"{dt.microsecond // 1000:03d}"
    return f"batch_{dt.strftime('%Y%m%d_%H%M%S')}_{ms_part}"


class BatchManager:
    """Manages isolated batch folders, protected input copies, logs, and cancellation."""

    def __init__(self, base_root: Optional[Path] = None) -> None:
        self.base_root: Path = Path(base_root) if base_root else DEFAULT_SETTINGS.base_batch_root
        self.base_root.mkdir(parents=True, exist_ok=True)
        self.workspace: Optional[BatchWorkspace] = None
        self.sources: List[InputSourceItem] = []
        self.activity_log: List[ActivityLogEntry] = []

    def log_event(
        self,
        stage: str,
        message: str,
        level: str = "info",
        details: Optional[dict] = None,
    ) -> ActivityLogEntry:
        """Append a sanitized event to the batch activity log."""
        safe_details: dict = {}
        if isinstance(details, dict):
            for k, v in details.items():
                safe_details[scrub_text(k)] = scrub_text(v) if isinstance(v, str) else v

        entry = ActivityLogEntry(
            timestamp=_utc_now_iso(),
            stage=scrub_text(stage),
            message=scrub_text(message),
            level=scrub_text(level) or "info",
            details=safe_details,
        )
        self.activity_log.append(entry)
        return entry

    def create_workspace(self, custom_batch_id: Optional[str] = None) -> BatchWorkspace:
        """Stage A: Create an isolated workspace with originals, working, and outputs folders."""
        batch_id = (custom_batch_id or "").strip() or generate_batch_id()
        root_dir = self.base_root / batch_id

        # If a collision ever happens down to the millisecond, append a counter
        counter = 1
        while root_dir.exists():
            batch_id = f"{batch_id}_{counter}"
            root_dir = self.base_root / batch_id
            counter += 1

        originals_dir = root_dir / "originals"
        working_dir = root_dir / "working"
        outputs_dir = root_dir / "outputs"

        originals_dir.mkdir(parents=True, exist_ok=False)
        working_dir.mkdir(parents=True, exist_ok=False)
        outputs_dir.mkdir(parents=True, exist_ok=False)

        self.workspace = BatchWorkspace(
            batch_id=batch_id,
            root_dir=str(root_dir),
            originals_dir=str(originals_dir),
            working_dir=str(working_dir),
            outputs_dir=str(outputs_dir),
            created_at=_utc_now_iso(),
            cancelled=False,
        )
        self.sources = []
        self.activity_log = []
        self.log_event(
            stage="Stage A",
            message=f"Created safe batch folder {batch_id}.",
            details={"batch_id": batch_id},
        )
        return self.workspace

    def save_uploaded_files(self, uploaded_files: Optional[List[Any]]) -> List[InputSourceItem]:
        """Copy uploaded files into originals/ as read-only copies; never alter originals."""
        if self.workspace is None:
            self.create_workspace()

        assert self.workspace is not None
        originals_path = Path(self.workspace.originals_dir)
        saved_items: List[InputSourceItem] = []

        for idx, up_file in enumerate(uploaded_files or [], start=1):
            if self.is_cancelled():
                self.log_event("Stage A", "Stopped saving uploaded files because Stop Now was pressed.", "warning")
                break

            raw_name = getattr(up_file, "name", f"uploaded_file_{idx}")
            safe_name = sanitize_filename(raw_name, fallback=f"uploaded_file_{idx}")
            dest_name = f"{idx:02d}_{safe_name}"
            dest_path = originals_path / dest_name
            ext = Path(safe_name).suffix.lower()

            try:
                if hasattr(up_file, "seek"):
                    try:
                        up_file.seek(0)
                    except Exception:
                        pass
                raw_bytes = up_file.getvalue() if hasattr(up_file, "getvalue") else up_file.read()
                if not isinstance(raw_bytes, (bytes, bytearray)):
                    raw_bytes = str(raw_bytes).encode("utf-8", errors="replace")

                with open(dest_path, "wb") as f_out:
                    f_out.write(raw_bytes)

                try:
                    os.chmod(dest_path, 0o444)
                except OSError:
                    pass

                item = InputSourceItem(
                    source_id=f"src_{idx:03d}",
                    source_name=scrub_text(raw_name),
                    source_kind="file",
                    extension=ext,
                    size_bytes=len(raw_bytes),
                    saved_copy_path=str(dest_path),
                    is_readable=True,
                )
            except Exception as exc:
                item = InputSourceItem(
                    source_id=f"src_{idx:03d}",
                    source_name=scrub_text(raw_name),
                    source_kind="file",
                    extension=ext,
                    size_bytes=0,
                    saved_copy_path=None,
                    is_readable=False,
                    error_reason=f"Could not save a safe working copy ({scrub_text(exc)}).",
                )

            saved_items.append(item)
            self.sources.append(item)

        self.log_event(
            stage="Stage A",
            message=f"Prepared {len(saved_items)} uploaded file copy/copies in read-only mode.",
            details={"uploaded_count": len(saved_items)},
        )
        return saved_items

    def save_pasted_text(self, pasted_text: Optional[str]) -> Optional[InputSourceItem]:
        """Save non-empty pasted text into working/pasted_input.txt without touching external data."""
        if self.workspace is None:
            self.create_workspace()

        assert self.workspace is not None
        text_val = "" if pasted_text is None else str(pasted_text)
        if not text_val.strip():
            return None

        working_path = Path(self.workspace.working_dir)
        text_file = working_path / "pasted_input.txt"
        encoded = text_val.encode("utf-8", errors="replace")
        text_file.write_bytes(encoded)

        item = InputSourceItem(
            source_id=f"src_{len(self.sources) + 1:03d}",
            source_name="Pasted Text",
            source_kind="pasted_text",
            extension=".txt",
            size_bytes=len(encoded),
            saved_copy_path=str(text_file),
            is_readable=True,
        )
        self.sources.append(item)
        self.log_event(
            stage="Stage A",
            message="Saved pasted text into the batch working folder.",
            details={"pasted_chars": len(text_val)},
        )
        return item
     

    # -----------------------------------------------------------------------
    # Cancellation ("Stop Now"), Activity Log Export & Cleanup Helpers
    # -----------------------------------------------------------------------

    def request_cancel(self) -> None:
        """Mark the current batch run as cancelled so stages stop safely."""
        if self.workspace is not None:
            self.workspace.cancelled = True
        self.log_event(
            stage="Control",
            message="Stop Now requested; finishing current step safely.",
            level="warning",
        )

    def is_cancelled(self) -> bool:
        """Return True if cancellation has been requested for this batch."""
        return bool(self.workspace and self.workspace.cancelled)

    def get_activity_log_dicts(self) -> List[dict]:
        """Return activity log entries as plain sanitized dictionaries."""
        output: List[dict] = []
        for entry in self.activity_log:
            output.append(
                {
                    "timestamp": scrub_text(entry.timestamp),
                    "stage": scrub_text(entry.stage),
                    "message": scrub_text(entry.message),
                    "level": scrub_text(entry.level),
                    "details": {
                        scrub_text(k): (scrub_text(v) if isinstance(v, str) else v)
                        for k, v in (entry.details or {}).items()
                    },
                }
            )
        return output

    def cleanup_workspace(self) -> bool:
        """Remove this batch's temporary workspace folder if it exists."""
        if self.workspace is None:
            return False
        root = Path(self.workspace.root_dir)
        if not root.exists():
            return False
        try:
            # Restore write permissions on read-only original copies before deleting
            for p in root.rglob("*"):
                try:
                    os.chmod(p, 0o600)
                except OSError:
                    pass
            shutil.rmtree(root, ignore_errors=False)
            self.workspace = None
            return True
        except Exception:
            shutil.rmtree(root, ignore_errors=True)
            return False


def cleanup_stale_batches(base_root: Optional[Path] = None, keep_latest: int = 10) -> int:
    """Keep disk usage tidy on Render by pruning old batch folders past keep_latest."""
    root = Path(base_root) if base_root else DEFAULT_SETTINGS.base_batch_root
    if not root.exists() or not root.is_dir():
        return 0

    batch_dirs = [
        entry for entry in root.iterdir()
        if entry.is_dir() and entry.name.startswith("batch_")
    ]
    batch_dirs.sort(key=lambda p: p.stat().st_mtime if p.exists() else 0.0, reverse=True)

    removed = 0
    for stale_dir in batch_dirs[max(0, keep_latest):]:
        try:
            for child in stale_dir.rglob("*"):
                try:
                    os.chmod(child, 0o600)
                except OSError:
                    pass
            shutil.rmtree(stale_dir, ignore_errors=True)
            removed += 1
        except Exception:
            continue
    return removed 
