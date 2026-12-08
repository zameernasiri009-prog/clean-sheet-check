"""
exporters.py
Smart File & Document Cleaner (Clean CSV, XLSX, Summary & Activity Log Exporter — Stage H)

Covers:
- Exporting Clean & Ready items to CSV and XLSX
- Exporting Needs Checking items (with "Why It Was Flagged") to CSV and XLSX
- Writing a plain-English batch summary report (.txt) and sanitized activity log (.json)
- Writing output artifacts safely inside the batch's outputs/ directory
"""

from __future__ import annotations

import csv
import io
import json
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd

from config import OUTPUT_COLUMNS
from models import ExportBundle
from security_sanitizer import safe_resolve_output_path, scrub_records_list, scrub_text


PROBLEM_EXPORT_COLUMNS: List[str] = list(OUTPUT_COLUMNS) + ["Why It Was Flagged"]


def _rows_to_dataframe(rows: List[Dict[str, Any]], columns: List[str]) -> pd.DataFrame:
    """Convert a list of row dicts into a clean DataFrame with guaranteed columns."""
    safe_rows = scrub_records_list(rows or [])
    if not safe_rows:
        return pd.DataFrame(columns=columns)

    normalized_dicts: List[Dict[str, str]] = []
    for r in safe_rows:
        item: Dict[str, str] = {}
        for col in columns:
            val = r.get(col, "")
            item[col] = scrub_text("" if val is None else str(val)).strip()
        normalized_dicts.append(item)

    return pd.DataFrame(normalized_dicts, columns=columns)


def build_csv_bytes(rows: List[Dict[str, Any]], columns: List[str]) -> bytes:
    """Serialize rows into UTF-8 BOM CSV bytes for smooth Excel/spreadsheet opening."""
    df = _rows_to_dataframe(rows, columns)
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=columns, extrasaction="ignore")
    writer.writeheader()
    for _, series in df.iterrows():
        writer.writerow({col: series.get(col, "") for col in columns})
    return buf.getvalue().encode("utf-8-sig")


def build_xlsx_bytes(
    clean_rows: List[Dict[str, Any]],
    problem_rows: Optional[List[Dict[str, Any]]] = None,
    summary_lines: Optional[List[str]] = None,
) -> bytes:
    """Build a multi-sheet .xlsx workbook in memory using openpyxl."""
    clean_df = _rows_to_dataframe(clean_rows, OUTPUT_COLUMNS)
    prob_df = _rows_to_dataframe(problem_rows or [], PROBLEM_EXPORT_COLUMNS)

    sum_rows: List[Dict[str, str]] = []
    for idx, line in enumerate(summary_lines or [], start=1):
        sum_rows.append({"Line": str(idx), "Summary": scrub_text(line)})
    sum_df = (
        pd.DataFrame(sum_rows, columns=["Line", "Summary"])
        if sum_rows
        else pd.DataFrame(columns=["Line", "Summary"])
    )

    out_buf = io.BytesIO()
    with pd.ExcelWriter(out_buf, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Clean_and_Ready", index=False)
        prob_df.to_excel(writer, sheet_name="Needs_Checking", index=False)
        sum_df.to_excel(writer, sheet_name="Batch_Summary", index=False)

    out_buf.seek(0)
    return out_buf.getvalue()


def build_summary_text(
    batch_id: str,
    preset_name: str,
    total_sources: int,
    clean_count: int,
    problem_count: int,
    routing_notes: List[str],
    reason_counts: Dict[str, int],
    redactions_applied: int = 0,
    stopped_early: bool = False,
) -> str:
    """Build a clear plain-English summary report for non-technical users."""
    lines: List[str] = [
        "SMART FILE & DOCUMENT CLEANER — BATCH SUMMARY",
        "=" * 48,
        f"Batch ID: {scrub_text(batch_id)}",
        f"Preset Used: {scrub_text(preset_name)}",
        f"Sources Checked: {int(total_sources)}",
        f"Clean & Ready Items: {int(clean_count)}",
        f"Needs Checking Items: {int(problem_count)}",
        f"Status: {'Stopped Early (Partial Results Saved)' if stopped_early else 'Completed'}",
        f"Secrets/Codes Scrubbed in Final Audit: {int(redactions_applied)}",
        "",
        "WHAT HAPPENS NEXT",
        "-" * 48,
    ]

    for note in routing_notes or []:
        lines.append(f"- {scrub_text(note)}")

    lines.extend(["", "WHY ITEMS WERE FLAGGED", "-" * 48])
    if reason_counts:
        for reason, cnt in sorted(
            reason_counts.items(),
            key=lambda pair: (-int(pair[1]), str(pair[0])),
        ):
            lines.append(f"- {scrub_text(reason)}: {int(cnt)}")
    else:
        lines.append("- None")

    return "\n".join(lines).strip() + "\n"


def _write_bytes_safely(outputs_dir: Path, filename: str, payload: bytes) -> Optional[str]:
    """Write bytes to outputs_dir after path containment validation."""
    target_path, err = safe_resolve_output_path(outputs_dir, filename)
    if err or target_path is None:
        return None
    target_path.write_bytes(payload)
    return str(target_path)


class ResultExporter:
    """Stage H exporter creating CSV, XLSX, summary text, and JSON activity log artifacts."""

    def __init__(self, outputs_dir: Path) -> None:
        self.outputs_dir = Path(outputs_dir)
        self.outputs_dir.mkdir(parents=True, exist_ok=True)

    def export_batch(
        self,
        batch_id: str,
        preset_name: str,
        total_sources: int,
        clean_rows: List[Dict[str, Any]],
        problem_rows: List[Dict[str, Any]],
        routing_notes: List[str],
        reason_counts: Dict[str, int],
        activity_log: List[Dict[str, Any]],
        redactions_applied: int = 0,
        stopped_early: bool = False,
    ) -> ExportBundle:
        """Generate all export byte buffers and persist files safely inside outputs_dir."""
        clean_csv = build_csv_bytes(clean_rows, OUTPUT_COLUMNS)
        problem_csv = build_csv_bytes(problem_rows, PROBLEM_EXPORT_COLUMNS)
        clean_xlsx = build_xlsx_bytes(
            clean_rows=clean_rows,
            problem_rows=problem_rows,
            summary_lines=routing_notes,
        )

        summary_str = build_summary_text(
            batch_id=batch_id,
            preset_name=preset_name,
            total_sources=total_sources,
            clean_count=len(clean_rows or []),
            problem_count=len(problem_rows or []),
            routing_notes=routing_notes,
            reason_counts=reason_counts,
            redactions_applied=redactions_applied,
            stopped_early=stopped_early,
        )
        summary_bytes = summary_str.encode("utf-8")

        safe_log_entries = scrub_records_list(activity_log or [])
        log_payload = {
            "batch_id": scrub_text(batch_id),
            "preset_name": scrub_text(preset_name),
            "clean_count": len(clean_rows or []),
            "problem_count": len(problem_rows or []),
            "redactions_applied": int(redactions_applied),
            "stopped_early": bool(stopped_early),
            "activity_log": safe_log_entries,
        }
        log_bytes = json.dumps(log_payload, indent=2, ensure_ascii=False).encode("utf-8")

        clean_csv_path = _write_bytes_safely(self.outputs_dir, f"{batch_id}_clean_ready.csv", clean_csv)
        problem_csv_path = _write_bytes_safely(self.outputs_dir, f"{batch_id}_needs_checking.csv", problem_csv)
        clean_xlsx_path = _write_bytes_safely(self.outputs_dir, f"{batch_id}_cleaned_workbook.xlsx", clean_xlsx)
        summary_path = _write_bytes_safely(self.outputs_dir, f"{batch_id}_summary.txt", summary_bytes)
        log_path = _write_bytes_safely(self.outputs_dir, f"{batch_id}_activity_log.json", log_bytes)

        return ExportBundle(
            clean_csv_bytes=clean_csv,
            problem_csv_bytes=problem_csv,
            clean_xlsx_bytes=clean_xlsx,
            summary_text=summary_str,
            activity_log_json=log_bytes.decode("utf-8"),
            clean_csv_path=clean_csv_path,
            problem_csv_path=problem_csv_path,
            clean_xlsx_path=clean_xlsx_path,
            summary_path=summary_path,
            activity_log_path=log_path,
        )
