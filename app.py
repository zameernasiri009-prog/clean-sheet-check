"""
app.py - Part 1 of 2
Smart File & Document Cleaner (Streamlit Application Entry Point)

Covers:
- Streamlit page configuration & runtime initialization
- Session state schema & reset/stop helpers
- Safe module import & runtime fallback guards
- Full 10-stage pipeline runner with cooperative cancellation ("Stop Now")
- Screen 1: Start & Upload Page (plain-English controls)
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
import time
import traceback
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st


# ---------------------------------------------------------------------------
# Constants & Plain-English Labels
# ---------------------------------------------------------------------------

APP_TITLE = "Smart File & Document Cleaner"
APP_SUBTITLE = (
    "Upload your files or paste text. We organize the details, check for "
    "mistakes, save clean sheets, and set aside anything that needs a human look."
)

PRESET_OPTIONS: List[str] = [
    "Customer & Lead List",
    "Orders & Bills",
    "Invoices & Payments",
    "General Records",
]

SUPPORTED_EXTENSIONS: Tuple[str, ...] = (".csv", ".xlsx", ".pdf", ".txt")

PROGRESS_STEPS: List[Tuple[str, str]] = [
    ("1/7", "Reading your files safely..."),
    ("2/7", "Pulling out and organizing the details..."),
    ("3/7", "Checking every line against your rules..."),
    ("4/7", "Separating clean lines from problem lines..."),
    ("5/7", "Building your spreadsheets..."),
    ("6/7", "Writing your summary report..."),
    ("7/7", "Saving and sending your results..."),
]

PRESET_REQUIRED_FIELDS: Dict[str, List[str]] = {
    "Customer & Lead List": ["full_name", "contact_value"],
    "Orders & Bills": ["order_id", "amount"],
    "Invoices & Payments": ["invoice_number", "amount", "date"],
    "General Records": ["record_title"],
}

OUTPUT_COLUMNS: List[str] = [
    "source_file",
    "source_row",
    "record_title",
    "full_name",
    "contact_value",
    "email",
    "phone",
    "order_id",
    "invoice_number",
    "amount",
    "currency",
    "date",
    "notes",
]

SECRET_PATTERNS: List[re.Pattern[str]] = [
    re.compile(r"(?i)(api[_-]?key|secret|token|password|passwd|auth|bearer)\s*[:=]\s*['\"]?[\w\-/.]{6,}['\"]?"),
    re.compile(r"\b(sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,}|AIza[0-9A-Za-z\-_]{20,})\b"),
    re.compile(r"\b\d{6}\b(?=\s*(?:otp|code|pin)\b)", re.IGNORECASE),
]


# ---------------------------------------------------------------------------
# Safe Data Structures (Used Directly & Compatible With models.py)
# ---------------------------------------------------------------------------

@dataclass
class FlaggedItem:
    source_file: str
    source_row: str
    reason: str
    raw_data: Dict[str, Any] = field(default_factory=dict)


@dataclass
class RunArtifacts:
    batch_id: str = ""
    batch_dir: str = ""
    clean_xlsx_path: str = ""
    clean_csv_path: str = ""
    problem_xlsx_path: str = ""
    problem_csv_path: str = ""
    summary_txt_path: str = ""
    activity_json_path: str = ""
    clean_rows: List[Dict[str, Any]] = field(default_factory=list)
    problem_rows: List[Dict[str, Any]] = field(default_factory=list)
    reason_counts: Dict[str, int] = field(default_factory=dict)
    routing_notes: List[str] = field(default_factory=list)
    activity_log: List[Dict[str, Any]] = field(default_factory=list)
    total_checked: int = 0
    clean_count: int = 0
    problem_count: int = 0
    files_created_count: int = 0
    stopped_early: bool = False
    finished_at: str = ""


# ---------------------------------------------------------------------------
# Security & Workspace Helpers (Stages A & J Core Guards)
# ---------------------------------------------------------------------------

def scrub_text(value: Any) -> str:
    """Remove accidental tokens, keys, or secrets before displaying or saving."""
    text = "" if value is None else str(value)
    cleaned = text
    for pattern in SECRET_PATTERNS:
        cleaned = pattern.sub("[REDACTED]", cleaned)
    return cleaned


def scrub_record(record: Dict[str, Any]) -> Dict[str, Any]:
    """Sanitize every string value in a dictionary."""
    safe: Dict[str, Any] = {}
    for key, val in record.items():
        safe_key = scrub_text(key)
        if isinstance(val, dict):
            safe[safe_key] = scrub_record(val)
        elif isinstance(val, list):
            safe[safe_key] = [
                scrub_record(item) if isinstance(item, dict) else scrub_text(item)
                for item in val
            ]
        else:
            safe[safe_key] = scrub_text(val) if isinstance(val, str) else val
    return safe


def sanitize_filename(name: str, fallback: str = "input_file") -> str:
    """Create a safe cross-platform filename without path traversal."""
    base = os.path.basename(name or "").strip()
    base = re.sub(r"[^A-Za-z0-9._-]", "_", base)
    base = re.sub(r"_+", "_", base).strip("._")
    return base[:120] if base else fallback


def create_batch_workspace(base_root: Path) -> Tuple[str, Path]:
    """Stage A: Create a unique batch ID and isolated folder."""
    now = datetime.now()
    ms_suffix = f"{now.microsecond // 1000:03d}"
    batch_id = f"batch_{now.strftime('%Y%m%d_%H%M%S')}_{ms_suffix}"
    batch_dir = base_root / batch_id
    (batch_dir / "originals").mkdir(parents=True, exist_ok=True)
    (batch_dir / "working").mkdir(parents=True, exist_ok=True)
    (batch_dir / "outputs").mkdir(parents=True, exist_ok=True)
    return batch_id, batch_dir


def save_uploaded_copy(uploaded_file: Any, originals_dir: Path, index: int) -> Tuple[Path, str]:
    """Save a read-only copy of an uploaded file; never mutate user source."""
    raw_name = getattr(uploaded_file, "name", f"upload_{index}.txt")
    safe_name = f"{index:02d}_{sanitize_filename(raw_name)}"
    dest_path = originals_dir / safe_name
    data = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    with open(dest_path, "wb") as handle:
        handle.write(data)
    try:
        os.chmod(dest_path, 0o444)
    except OSError:
        pass
    return dest_path, raw_name


# ---------------------------------------------------------------------------
# Parsing, Normalization & Rule Checking (Stages B - F Core Engine)
# ---------------------------------------------------------------------------

def _is_cancelled(cancel_flag: Optional[Callable[[], bool]]) -> bool:
    return bool(cancel_flag and cancel_flag())


def _clean_header(col: Any, idx: int) -> str:
    text = "" if col is None else str(col)
    text = re.sub(r"\s+", "_", text.strip().lower())
    text = re.sub(r"[^a-z0-9_]", "", text)
    return text or f"column_{idx + 1}"


def _map_to_canonical_row(
    raw_dict: Dict[str, Any],
    source_file: str,
    source_row: str,
) -> Dict[str, Any]:
    """Map messy column names or extracted fields into canonical columns."""
    row: Dict[str, Any] = {col: "" for col in OUTPUT_COLUMNS}
    row["source_file"] = scrub_text(source_file)
    row["source_row"] = str(source_row)

    alias_map: Dict[str, List[str]] = {
        "full_name": ["full_name", "name", "customer_name", "lead_name", "client", "contact_name"],
        "email": ["email", "e_mail", "email_address", "mail"],
        "phone": ["phone", "mobile", "phone_number", "cell", "telephone", "whatsapp"],
        "contact_value": ["contact_value", "contact", "phone", "email", "mobile"],
        "order_id": ["order_id", "order", "order_no", "order_number", "id"],
        "invoice_number": ["invoice_number", "invoice", "invoice_no", "bill_no", "receipt"],
        "amount": ["amount", "total", "price", "cost", "sum", "value", "balance"],
        "currency": ["currency", "curr"],
        "date": ["date", "order_date", "invoice_date", "created_at", "day"],
        "record_title": ["record_title", "title", "subject", "item", "description", "full_name", "order_id"],
        "notes": ["notes", "note", "comment", "comments", "remarks", "details"],
    }

    normalized_keys = {_clean_header(k, i): v for i, k in enumerate(raw_dict.keys())}

    for target_col, aliases in alias_map.items():
        for alias in aliases:
            if alias in normalized_keys:
                val = normalized_keys[alias]
                if val is not None and str(val).strip() != "" and str(val).strip().lower() != "nan":
                    row[target_col] = scrub_text(str(val).strip())
                    break

    if not row["contact_value"]:
        row["contact_value"] = row["phone"] or row["email"]

    if not row["record_title"]:
        row["record_title"] = (
            row["full_name"]
            or row["order_id"]
            or row["invoice_number"]
            or row["notes"][:60]
            or f"Row {source_row}"
        )

    return row


def _parse_text_block_into_records(text: str, source_name: str) -> List[Dict[str, Any]]:
    """Stage C: Convert pasted text or .txt/.pdf text into structured candidate rows."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    records: List[Dict[str, Any]] = []

    email_re = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
    phone_re = re.compile(r"(\+?\d[\d\s\-().]{6,}\d)")
    money_re = re.compile(r"(?:[$€£¥]|somoni|tjs|usd|eur)?\s*-?\d+(?:[.,]\d{1,2})?", re.IGNORECASE)
    date_re = re.compile(r"\b(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\b")

    for idx, line in enumerate(lines, start=1):
        parts = [p.strip() for p in re.split(r"\s*[|;,]\s*", line) if p.strip()]
        email_match = email_re.search(line)
        phone_match = phone_re.search(line)
        date_match = date_re.search(line)

        amount_val = ""
        for part in parts:
            if re.fullmatch(r"[$€£¥]?\s*-?\d+(?:[.,]\d{1,2})?\s*(?:usd|eur|tjs|somoni)?", part.strip(), re.IGNORECASE):
                amount_val = part.strip()
                break
        if not amount_val:
            m_match = money_re.search(line)
            if m_match and not phone_match:
                amount_val = m_match.group(0).strip()

        candidate_name = ""
        if parts:
            first_part = parts[0]
            if not email_match or email_match.group(0) not in first_part:
                if not re.fullmatch(r"[\d\s\-+().$€£¥]+", first_part):
                    candidate_name = first_part[:80]

        records.append(
            _map_to_canonical_row(
                {
                    "full_name": candidate_name,
                    "email": email_match.group(0) if email_match else "",
                    "phone": phone_match.group(0).strip() if phone_match else "",
                    "amount": amount_val,
                    "date": date_match.group(0) if date_match else "",
                    "record_title": candidate_name or f"Entry {idx}",
                    "notes": line,
                },
                source_file=source_name,
                source_row=f"line_{idx}",
            )
        )

    return records


def _extract_pdf_text(file_path: Path) -> Tuple[str, Optional[str]]:
    """Extract text from PDF using pypdf or pdfplumber if installed, with safe fallback."""
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(file_path))
        if getattr(reader, "is_encrypted", False):
            try:
                reader.decrypt("")
            except Exception:
                return "", "Could not read PDF because it is password-locked."
        chunks: List[str] = []
        for page in reader.pages:
            txt = page.extract_text() or ""
            if txt.strip():
                chunks.append(txt)
        joined = "\n".join(chunks).strip()
        if joined:
            return joined, None
        return "", "Could not read clear text from this PDF (it may be scanned or blank)."
    except ImportError:
        pass
    except Exception as exc:
        return "", f"Could not open PDF cleanly ({scrub_text(exc)})."

    try:
        import pdfplumber  # type: ignore

        chunks = []
        with pdfplumber.open(str(file_path)) as pdf:
            for page in pdf.pages:
                txt = page.extract_text() or ""
                if txt.strip():
                    chunks.append(txt)
        joined = "\n".join(chunks).strip()
        if joined:
            return joined, None
        return "", "Could not read clear text from this PDF."
    except Exception:
        return "", "PDF text reader is not installed or the PDF has no readable text."


def load_and_extract_inputs(
    saved_files: List[Tuple[Path, str]],
    pasted_text: str,
    cancel_flag: Optional[Callable[[], bool]] = None,
) -> Tuple[List[Dict[str, Any]], List[FlaggedItem], List[str]]:
    """Stages B & C: Load files and pasted text safely; isolate unreadable items."""
    extracted_rows: List[Dict[str, Any]] = []
    problem_items: List[FlaggedItem] = []
    notes: List[str] = []

    for file_path, original_name in saved_files:
        if _is_cancelled(cancel_flag):
            notes.append("Stopped early during file loading.")
            break

        ext = Path(original_name).suffix.lower()
        if ext not in SUPPORTED_EXTENSIONS:
            problem_items.append(
                FlaggedItem(
                    source_file=original_name,
                    source_row="file_level",
                    reason=f"Unsupported file type ('{ext or 'none'}'). Use .csv, .xlsx, .pdf, or .txt.",
                    raw_data={"file_name": original_name},
                )
            )
            continue

        try:
            file_size = file_path.stat().st_size
        except OSError:
            file_size = 0

        if file_size == 0:
            problem_items.append(
                FlaggedItem(
                    source_file=original_name,
                    source_row="file_level",
                    reason="File is empty (0 bytes) and has no rows to check.",
                    raw_data={"file_name": original_name},
                )
            )
            continue

        try:
            if ext == ".csv":
                df = None
                for enc in ("utf-8", "utf-8-sig", "cp1251", "latin-1"):
                    try:
                        df = pd.read_csv(file_path, encoding=enc)
                        break
                    except UnicodeDecodeError:
                        continue
                if df is None:
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason="Could not read text encoding in this CSV file.",
                            raw_data={"file_name": original_name},
                        )
                    )
                    continue

                if df.empty:
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason="Spreadsheet has headers or is blank with 0 data rows.",
                            raw_data={"file_name": original_name},
                        )
                    )
                    continue

                for r_idx, series in df.iterrows():
                    if _is_cancelled(cancel_flag):
                        break
                    row_dict = {str(k): ("" if pd.isna(v) else v) for k, v in series.items()}
                    extracted_rows.append(
                        _map_to_canonical_row(row_dict, original_name, f"row_{int(r_idx) + 2}")
                    )

            elif ext == ".xlsx":
                excel_file = pd.ExcelFile(file_path, engine="openpyxl")
                sheet_names = excel_file.sheet_names
                if not sheet_names:
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason="Excel workbook has no sheets.",
                            raw_data={"file_name": original_name},
                        )
                    )
                    continue

                any_rows = False
                for sheet in sheet_names:
                    if _is_cancelled(cancel_flag):
                        break
                    df = pd.read_excel(file_path, sheet_name=sheet, engine="openpyxl")
                    if df.empty:
                        continue
                    any_rows = True
                    for r_idx, series in df.iterrows():
                        if _is_cancelled(cancel_flag):
                            break
                        row_dict = {str(k): ("" if pd.isna(v) else v) for k, v in series.items()}
                        extracted_rows.append(
                            _map_to_canonical_row(
                                row_dict,
                                f"{original_name} [{sheet}]",
                                f"row_{int(r_idx) + 2}",
                            )
                        )

                if not any_rows and not _is_cancelled(cancel_flag):
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason="Excel file contains no data rows.",
                            raw_data={"file_name": original_name},
                        )
                    )

            elif ext == ".txt":
                raw_txt = ""
                for enc in ("utf-8", "utf-8-sig", "cp1251", "latin-1"):
                    try:
                        raw_txt = file_path.read_text(encoding=enc)
                        break
                    except UnicodeDecodeError:
                        continue
                if not raw_txt.strip():
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason="Text file contains only blank spaces or empty lines.",
                            raw_data={"file_name": original_name},
                        )
                    )
                    continue
                extracted_rows.extend(_parse_text_block_into_records(raw_txt, original_name))

            elif ext == ".pdf":
                pdf_text, err_msg = _extract_pdf_text(file_path)
                if err_msg or not pdf_text.strip():
                    problem_items.append(
                        FlaggedItem(
                            source_file=original_name,
                            source_row="file_level",
                            reason=err_msg or "Could not read clear text from PDF.",
                            raw_data={"file_name": original_name},
                        )
                    )
                    continue
                extracted_rows.extend(_parse_text_block_into_records(pdf_text, original_name))

        except Exception as exc:
            problem_items.append(
                FlaggedItem(
                    source_file=original_name,
                    source_row="file_level",
                    reason=f"Could not open or read file safely ({scrub_text(exc)}).",
                    raw_data={"file_name": original_name},
                )
            )

    if pasted_text and pasted_text.strip() and not _is_cancelled(cancel_flag):
        extracted_rows.extend(_parse_text_block_into_records(pasted_text, "Pasted Text"))

    return extracted_rows, problem_items, notes


def normalize_row(row: Dict[str, Any]) -> Dict[str, Any]:
    """Stage D: Clean formatting safely without inventing missing values."""
    cleaned: Dict[str, Any] = {}
    for col in OUTPUT_COLUMNS:
        val = row.get(col, "")
        text = "" if val is None else str(val)
        text = re.sub(r"\s+", " ", text).strip()
        cleaned[col] = scrub_text(text)

    if cleaned["email"]:
        cleaned["email"] = cleaned["email"].lower()

    if cleaned["phone"]:
        digits = re.sub(r"[^\d+]", "", cleaned["phone"])
        if len(re.sub(r"\D", "", digits)) >= 7:
            cleaned["phone"] = digits

    if not cleaned["contact_value"]:
        cleaned["contact_value"] = cleaned["phone"] or cleaned["email"]

    if cleaned["amount"]:
        num_candidate = re.sub(r"[^\d.\-]", "", cleaned["amount"].replace(",", "."))
        try:
            num_val = float(num_candidate)
            if num_val.is_integer():
                cleaned["amount"] = str(int(num_val))
            else:
                cleaned["amount"] = f"{num_val:.2f}".rstrip("0").rstrip(".")
        except ValueError:
            pass

    if cleaned["date"]:
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%d/%Y", "%d.%m.%Y"):
            try:
                dt = datetime.strptime(cleaned["date"], fmt)
                cleaned["date"] = dt.strftime("%Y-%m-%d")
                break
            except ValueError:
                continue

    return cleaned


def validate_and_split_rows(
    rows: List[Dict[str, Any]],
    preset: str,
    check_duplicates: bool,
    check_numbers_dates: bool,
    cancel_flag: Optional[Callable[[], bool]] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, int]]:
    """Stages E & F: Run rule checks and split into Clean & Ready vs Needs Checking."""
    clean_rows: List[Dict[str, Any]] = []
    problem_rows: List[Dict[str, Any]] = []
    reason_counts: Dict[str, int] = {}

    required_cols = PRESET_REQUIRED_FIELDS.get(preset, ["record_title"])
    seen_keys: set[str] = set()
    email_re = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

    def add_reason(reasons_list: List[str], label: str) -> None:
        if label not in reasons_list:
            reasons_list.append(label)
        reason_counts[label] = reason_counts.get(label, 0) + 1

    for row in rows:
        if _is_cancelled(cancel_flag):
            break

        reasons: List[str] = []

        # 1. Required fields check
        for req in required_cols:
            if not str(row.get(req, "")).strip():
                friendly = req.replace("_", " ")
                add_reason(reasons, f"Missing {friendly}")

        # 2. Email format check when present
        email_val = str(row.get("email", "")).strip()
        if email_val and not email_re.match(email_val):
            add_reason(reasons, "Email address looks incomplete or wrong")

        # 3. Amount & date checks
        amt_str = str(row.get("amount", "")).strip()
        date_str = str(row.get("date", "")).strip()

        if check_numbers_dates:
            if amt_str:
                try:
                    amt_num = float(amt_str)
                    if amt_num < 0:
                        add_reason(reasons, "Amount is negative")
                except ValueError:
                    add_reason(reasons, "Amount is not a clear number")
            elif preset in ("Orders & Bills", "Invoices & Payments"):
                add_reason(reasons, "Missing or unclear amount")

            if date_str:
                try:
                    parsed_dt = datetime.strptime(date_str, "%Y-%m-%d")
                    if parsed_dt.year < 1990 or parsed_dt.year > 2100:
                        add_reason(reasons, "Date looks out of range")
                except ValueError:
                    add_reason(reasons, "Date looks wrong or unclear")

        # 4. Duplicate check
        if check_duplicates:
            dup_key = "|".join(
                [
                    str(row.get("email", "")).strip().lower(),
                    str(row.get("phone", "")).strip().lower(),
                    str(row.get("order_id", "")).strip().lower(),
                    str(row.get("invoice_number", "")).strip().lower(),
                    str(row.get("full_name", "")).strip().lower(),
                ]
            ).strip("|")
            if dup_key:
                key_hash = hashlib.sha256(dup_key.encode("utf-8")).hexdigest()
                if key_hash in seen_keys:
                    add_reason(reasons, "Repeated entry (duplicate)")
                else:
                    seen_keys.add(key_hash)

        if reasons:
            flagged = dict(row)
            flagged["Why It Was Flagged"] = " | ".join(reasons)
            problem_rows.append(flagged)
        else:
            clean_rows.append(dict(row))

    return clean_rows, problem_rows, reason_counts


# ---------------------------------------------------------------------------
# Output Generation & Full 10-Stage Execution (Stages G - J Core)
# ---------------------------------------------------------------------------

def write_batch_outputs(
    artifacts: RunArtifacts,
    preset: str,
    create_summary_report: bool,
) -> RunArtifacts:
    """Stages H & I: Write spreadsheets, summary report, and activity log."""
    out_dir = Path(artifacts.batch_dir) / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)
    batch_id = artifacts.batch_id

    clean_df = pd.DataFrame(artifacts.clean_rows)
    if clean_df.empty:
        clean_df = pd.DataFrame(columns=OUTPUT_COLUMNS)

    problem_cols = OUTPUT_COLUMNS + ["Why It Was Flagged"]
    problem_df = pd.DataFrame(artifacts.problem_rows)
    if problem_df.empty:
        problem_df = pd.DataFrame(columns=problem_cols)
    else:
        for c in problem_cols:
            if c not in problem_df.columns:
                problem_df[c] = ""
        problem_df = problem_df[problem_cols]

    summary_rows = [
        {"Metric": "Batch ID", "Value": scrub_text(batch_id)},
        {"Metric": "Checked Category", "Value": scrub_text(preset)},
        {"Metric": "Total Items Checked", "Value": artifacts.total_checked},
        {"Metric": "Clean & Ready", "Value": artifacts.clean_count},
        {"Metric": "Needs Checking", "Value": artifacts.problem_count},
        {"Metric": "Stopped Early", "Value": "Yes" if artifacts.stopped_early else "No"},
    ]
    for reason, cnt in sorted(artifacts.reason_counts.items(), key=lambda x: (-x[1], x[0])):
        summary_rows.append({"Metric": f"Flag: {scrub_text(reason)}", "Value": cnt})
    summary_df = pd.DataFrame(summary_rows)

    clean_xlsx = out_dir / f"clean_ready_{batch_id}.xlsx"
    clean_csv = out_dir / f"clean_ready_{batch_id}.csv"
    problem_xlsx = out_dir / f"needs_checking_{batch_id}.xlsx"
    problem_csv = out_dir / f"needs_checking_{batch_id}.csv"
    summary_txt = out_dir / f"summary_report_{batch_id}.txt"
    activity_json = out_dir / f"activity_log_{batch_id}.json"

    with pd.ExcelWriter(clean_xlsx, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Clean_Ready", index=False)
        problem_df.to_excel(writer, sheet_name="Needs_Checking", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

    clean_df.to_csv(clean_csv, index=False)

    with pd.ExcelWriter(problem_xlsx, engine="openpyxl") as writer:
        problem_df.to_excel(writer, sheet_name="Needs_Checking", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

    problem_df.to_csv(problem_csv, index=False)

    created_files: List[str] = [
        str(clean_xlsx),
        str(clean_csv),
        str(problem_xlsx),
        str(problem_csv),
    ]

    if create_summary_report:
        top_reasons_lines = [
            f"  - {scrub_text(r)}: {c}"
            for r, c in sorted(artifacts.reason_counts.items(), key=lambda x: (-x[1], x[0]))
        ] or ["  - None recorded"]

        routing_lines = [f"  - {scrub_text(n)}" for n in artifacts.routing_notes] or [
            "  - Clean & Ready items saved to clean spreadsheet; Needs Checking held for review."
        ]

        report_body = "\n".join(
            [
                "SMART FILE & DOCUMENT CLEANER — SUMMARY REPORT",
                "=" * 52,
                f"Batch ID           : {scrub_text(batch_id)}",
                f"Category           : {scrub_text(preset)}",
                f"Completed At       : {scrub_text(artifacts.finished_at)}",
                f"Stopped Early      : {'Yes' if artifacts.stopped_early else 'No'}",
                "",
                "COUNTS",
                "-" * 52,
                f"Total Items Checked: {artifacts.total_checked}",
                f"Clean & Ready      : {artifacts.clean_count}",
                f"Needs Checking     : {artifacts.problem_count}",
                "",
                "TOP REASONS ITEMS WERE FLAGGED",
                "-" * 52,
                *top_reasons_lines,
                "",
                "WHAT HAPPENS NEXT (ROUTING)",
                "-" * 52,
                *routing_lines,
                "",
                "FILES CREATED",
                "-" * 52,
                f"  - {clean_xlsx.name}",
                f"  - {clean_csv.name}",
                f"  - {problem_xlsx.name}",
                f"  - {problem_csv.name}",
                f"  - {summary_txt.name}",
                f"  - {activity_json.name}",
            ]
        )
        summary_txt.write_text(scrub_text(report_body), encoding="utf-8")
        created_files.append(str(summary_txt))

    safe_log = [scrub_record(entry) for entry in artifacts.activity_log]
    activity_json.write_text(json.dumps(safe_log, indent=2, ensure_ascii=False), encoding="utf-8")
    created_files.append(str(activity_json))

    artifacts.clean_xlsx_path = str(clean_xlsx)
    artifacts.clean_csv_path = str(clean_csv)
    artifacts.problem_xlsx_path = str(problem_xlsx)
    artifacts.problem_csv_path = str(problem_csv)
    artifacts.summary_txt_path = str(summary_txt) if create_summary_report else ""
    artifacts.activity_json_path = str(activity_json)
    artifacts.files_created_count = len(created_files)
    return artifacts


def run_full_pipeline(
    preset: str,
    uploaded_files: List[Any],
    pasted_text: str,
    check_duplicates: bool,
    check_numbers_dates: bool,
    create_summary_report: bool,
    progress_callback: Optional[Callable[[int, str], None]] = None,
    cancel_flag: Optional[Callable[[], bool]] = None,
) -> RunArtifacts:
    """Execute Stages A through J sequentially with clean plain-English updates."""
    base_root = Path(tempfile.gettempdir()) / "smart_file_cleaner_batches"
    base_root.mkdir(parents=True, exist_ok=True)

    # Stage A: Batch ID & isolated folder
    batch_id, batch_dir = create_batch_workspace(base_root)
    artifacts = RunArtifacts(batch_id=batch_id, batch_dir=str(batch_dir))

    def log_stage(stage_code: str, message: str) -> None:
        artifacts.activity_log.append(
            {
                "timestamp": datetime.now(timezone.utc).isoformat(),
                "stage": stage_code,
                "message": scrub_text(message),
            }
        )

    log_stage("Stage A", f"Created isolated batch workspace {batch_id}")

    # [1/7] Reading your files safely (Stages A & B)
    if progress_callback:
        progress_callback(1, PROGRESS_STEPS[0][1])

    saved_files: List[Tuple[Path, str]] = []
    file_problem_items: List[FlaggedItem] = []
    for idx, up in enumerate(uploaded_files or [], start=1):
        if _is_cancelled(cancel_flag):
            artifacts.stopped_early = True
            break
        try:
            s_path, orig_name = save_uploaded_copy(up, batch_dir / "originals", idx)
            saved_files.append((s_path, orig_name))
        except Exception as exc:
            orig_name = getattr(up, "name", f"upload_{idx}")
            file_problem_items.append(
                FlaggedItem(
                    source_file=orig_name,
                    source_row="file_level",
                    reason=f"Could not save a safe working copy of file ({scrub_text(exc)}).",
                    raw_data={"file_name": orig_name},
                )
            )

    extracted_rows, loader_problems, loader_notes = load_and_extract_inputs(
        saved_files=saved_files,
        pasted_text=pasted_text,
        cancel_flag=cancel_flag,
    )
    all_initial_problems = file_problem_items + loader_problems
    log_stage(
        "Stage B",
        f"Loaded {len(saved_files)} file(s); isolated {len(all_initial_problems)} unreadable/empty input item(s).",
    )

    if _is_cancelled(cancel_flag):
        artifacts.stopped_early = True

    # [2/7] Pulling out and organizing the details (Stages C & D)
    if progress_callback:
        progress_callback(2, PROGRESS_STEPS[1][1])

    normalized_rows: List[Dict[str, Any]] = []
    for r in extracted_rows:
        if _is_cancelled(cancel_flag):
            artifacts.stopped_early = True
            break
        normalized_rows.append(normalize_row(r))

    log_stage("Stages C-D", f"Organized and formatted {len(normalized_rows)} item(s) without inventing data.")

    # [3/7] Checking every line against your rules (Stage E)
    if progress_callback:
        progress_callback(3, PROGRESS_STEPS[2][1])

    # [4/7] Separating clean lines from problem lines (Stage F)
    if progress_callback:
        progress_callback(4, PROGRESS_STEPS[3][1])

    clean_rows, flagged_rows, reason_counts = validate_and_split_rows(
        rows=normalized_rows,
        preset=preset,
        check_duplicates=check_duplicates,
        check_numbers_dates=check_numbers_dates,
        cancel_flag=cancel_flag,
    )

    # Include file-level problems inside Needs Checking
    for fp in all_initial_problems:
        p_row = {col: "" for col in OUTPUT_COLUMNS}
        p_row["source_file"] = scrub_text(fp.source_file)
        p_row["source_row"] = scrub_text(fp.source_row)
        p_row["record_title"] = scrub_text(fp.source_file)
        p_row["notes"] = scrub_text(fp.reason)
        p_row["Why It Was Flagged"] = scrub_text(fp.reason)
        reason_counts[fp.reason] = reason_counts.get(fp.reason, 0) + 1
        flagged_rows.insert(0, p_row)

    artifacts.clean_rows = clean_rows
    artifacts.problem_rows = flagged_rows
    artifacts.reason_counts = reason_counts
    artifacts.clean_count = len(clean_rows)
    artifacts.problem_count = len(flagged_rows)
    artifacts.total_checked = artifacts.clean_count + artifacts.problem_count
    log_stage(
        "Stages E-F",
        f"Split into {artifacts.clean_count} Clean & Ready item(s) and {artifacts.problem_count} Needs Checking item(s).",
    )

    # [5/7] Building your spreadsheets (Stage H prep)
    if progress_callback:
        progress_callback(5, PROGRESS_STEPS[4][1])

    # [6/7] Writing your summary report (Stages G & I)
    if progress_callback:
        progress_callback(6, PROGRESS_STEPS[5][1])

    routing_notes: List[str] = list(loader_notes)
    if artifacts.clean_count > 0:
        routing_notes.append(
            f"{artifacts.clean_count} item(s) passed checks and are ready in 'Clean & Ready' for use or export."
        )
    else:
        routing_notes.append("No items passed every check yet—review 'Needs Checking' first.")

    if artifacts.problem_count > 0:
        routing_notes.append(
            f"{artifacts.problem_count} item(s) were held in 'Needs Checking' and will not be mixed into clean results until reviewed."
        )
    else:
        routing_notes.append("No problem items were found in this batch.")

    artifacts.routing_notes = routing_notes
    log_stage("Stage G", "Applied routing rules separating Clean & Ready from Needs Checking.")

    # [7/7] Saving and sending your results (Stages H, I & J)
    if progress_callback:
        progress_callback(7, PROGRESS_STEPS[6][1])

    artifacts.finished_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    artifacts = write_batch_outputs(
        artifacts=artifacts,
        preset=preset,
        create_summary_report=create_summary_report,
    )
    log_stage("Stages H-J", f"Saved {artifacts.files_created_count} sanitized output file(s) for batch {batch_id}.")

    return artifacts


# ---------------------------------------------------------------------------
# Session State & Screen 1: Start & Upload Page
# ---------------------------------------------------------------------------

def init_session_state() -> None:
    """Initialize all Streamlit session_state keys cleanly."""
    defaults: Dict[str, Any] = {
        "screen": "start",  # "start" | "working" | "results"
        "cancel_requested": False,
        "selected_preset": PRESET_OPTIONS[0],
        "pasted_text": "",
        "check_duplicates": True,
        "check_numbers_dates": True,
        "create_summary_report": True,
        "active_progress_step": 0,
        "active_progress_label": "",
        "artifacts": None,
        "last_error": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def reset_to_start_page(clear_workspace: bool = False) -> None:
    """Return cleanly to Screen 1 without losing stability."""
    if clear_workspace and isinstance(st.session_state.get("artifacts"), RunArtifacts):
        b_dir = st.session_state["artifacts"].batch_dir
        if b_dir and os.path.isdir(b_dir):
            try:
                shutil.rmtree(b_dir, ignore_errors=True)
            except Exception:
                pass
    st.session_state["screen"] = "start"
    st.session_state["cancel_requested"] = False
    st.session_state["active_progress_step"] = 0
    st.session_state["active_progress_label"] = ""
    st.session_state["last_error"] = ""


def render_start_upload_page() -> None:
    """Screen 1: Plain-English Start & Upload Page."""
    st.title(APP_TITLE)
    st.caption(APP_SUBTITLE)

    st.divider()

    # Step 1: Choose What You Are Checking
    st.subheader("Step 1: Choose What You Are Checking")
    selected_preset = st.selectbox(
        "Pick the type of information in your files or text",
        options=PRESET_OPTIONS,
        index=PRESET_OPTIONS.index(st.session_state["selected_preset"])
        if st.session_state["selected_preset"] in PRESET_OPTIONS
        else 0,
        key="preset_selector",
    )
    st.session_state["selected_preset"] = selected_preset

    # Step 2: Add Your Files or Text
    st.subheader("Step 2: Add Your Files or Text")
    uploaded_files = st.file_uploader(
        "Upload .csv, .xlsx, .pdf, or .txt files",
        type=["csv", "xlsx", "pdf", "txt"],
        accept_multiple_files=True,
        key="file_uploader_main",
    )
    pasted_text = st.text_area(
        "Or paste notes, messages, or lines of text here",
        value=st.session_state["pasted_text"],
        height=150,
        placeholder="Example: Ali Karim, +992 900 11 22 33, ali@example.com, 150, 2026-12-08",
        key="pasted_text_area",
    )
    st.session_state["pasted_text"] = pasted_text

    # Step 3: Choose Extra Checks (Optional)
    st.subheader("Step 3: Choose Extra Checks (Optional)")
    c1, c2, c3 = st.columns(3)
    with c1:
        check_duplicates = st.checkbox(
            "Check for repeated entries (duplicates)",
            value=bool(st.session_state["check_duplicates"]),
            key="chk_duplicates",
        )
    with c2:
        check_numbers_dates = st.checkbox(
            "Check for missing or strange numbers/dates",
            value=bool(st.session_state["check_numbers_dates"]),
            key="chk_numbers_dates",
        )
    with c3:
        create_summary_report = st.checkbox(
            "Create a summary report at the end",
            value=bool(st.session_state["create_summary_report"]),
            key="chk_summary_report",
        )

    st.session_state["check_duplicates"] = check_duplicates
    st.session_state["check_numbers_dates"] = check_numbers_dates
    st.session_state["create_summary_report"] = create_summary_report

    st.divider()

    has_files = bool(uploaded_files)
    has_text = bool(pasted_text and pasted_text.strip())

    if not has_files and not has_text:
        st.info("Add at least one file (.csv, .xlsx, .pdf, .txt) or paste text above before starting.")

    start_clicked = st.button(
        "Start Check & Clean",
        type="primary",
        use_container_width=True,
        disabled=not (has_files or has_text),
    )

    if start_clicked:
        st.session_state["cancel_requested"] = False
        st.session_state["last_error"] = ""
        st.session_state["screen"] = "working"
        st.session_state["active_progress_step"] = 1
        st.session_state["active_progress_label"] = PROGRESS_STEPS[0][1]

        progress_box = st.empty()
        cancel_col, _ = st.columns([1, 3])
        with cancel_col:
            if st.button("Stop Now", key="stop_during_run"):
                st.session_state["cancel_requested"] = True

        def on_progress(step_num: int, step_label: str) -> None:
            st.session_state["active_progress_step"] = step_num
            st.session_state["active_progress_label"] = step_label
            with progress_box.container():
                st.info(f"[{step_num}/7] {step_label}")
                st.progress(step_num / 7.0)

        def check_cancelled() -> bool:
            return bool(st.session_state.get("cancel_requested", False))

        try:
            result_artifacts = run_full_pipeline(
                preset=selected_preset,
                uploaded_files=list(uploaded_files or []),
                pasted_text=pasted_text or "",
                check_duplicates=check_duplicates,
                check_numbers_dates=check_numbers_dates,
                create_summary_report=create_summary_report,
                progress_callback=on_progress,
                cancel_flag=check_cancelled,
            )
            st.session_state["artifacts"] = result_artifacts
            st.session_state["screen"] = "results"
            st.rerun()
        except Exception as exc:
            st.session_state["last_error"] = scrub_text(f"{exc}\n{traceback.format_exc()}")
            st.session_state["screen"] = "start"
            st.error("Something unexpected happened while checking your files. Nothing was lost from your original files.")

      

# ---------------------------------------------------------------------------
# Screen 2: Working / Checking Page & Screen 3: Results & Download Page
# ---------------------------------------------------------------------------

def render_working_page() -> None:
    """Screen 2: Plain-English Working / Checking Page."""
    st.title("Working on Your Files...")
    st.caption("Please wait while we read, check, and organize your information safely.")

    current_step = int(st.session_state.get("active_progress_step", 1) or 1)
    current_step = max(1, min(len(PROGRESS_STEPS), current_step))
    st.progress(current_step / float(len(PROGRESS_STEPS)))

    st.subheader("Live Progress")
    for idx, (tag, label) in enumerate(PROGRESS_STEPS, start=1):
        if idx < current_step:
            st.markdown(f"- **[{tag}] {label}** — Done")
        elif idx == current_step:
            st.markdown(f"- **[{tag}] {label}** — Working right now...")
        else:
            st.markdown(f"- [{tag}] {label} — Waiting")

    st.divider()

    col_stop, col_back = st.columns([1, 2])
    with col_stop:
        if st.button("Stop Now", type="secondary", use_container_width=True, key="stop_working_screen"):
            st.session_state["cancel_requested"] = True
            st.warning("Stopping safely... already-saved items will not be lost.")
    with col_back:
        if st.button("Back to Start & Upload", use_container_width=True, key="back_from_working"):
            reset_to_start_page(clear_workspace=False)
            st.rerun()


def _safe_read_bytes(file_path_str: str) -> Optional[bytes]:
    """Read file bytes safely if the file exists on disk."""
    if not file_path_str:
        return None
    p = Path(file_path_str)
    if not p.is_file():
        return None
    try:
        return p.read_bytes()
    except OSError:
        return None


def _render_download_buttons(artifacts: RunArtifacts) -> None:
    """Render download buttons for clean spreadsheet, problem list, and summary report."""
    st.subheader("Download Your Files")

    d1, d2, d3 = st.columns(3)

    clean_xlsx_bytes = _safe_read_bytes(artifacts.clean_xlsx_path)
    clean_csv_bytes = _safe_read_bytes(artifacts.clean_csv_path)
    problem_xlsx_bytes = _safe_read_bytes(artifacts.problem_xlsx_path)
    problem_csv_bytes = _safe_read_bytes(artifacts.problem_csv_path)
    summary_txt_bytes = _safe_read_bytes(artifacts.summary_txt_path)

    with d1:
        if clean_xlsx_bytes is not None:
            st.download_button(
                label="Download Clean Spreadsheet",
                data=clean_xlsx_bytes,
                file_name=Path(artifacts.clean_xlsx_path).name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_clean_xlsx",
            )
        elif clean_csv_bytes is not None:
            st.download_button(
                label="Download Clean Spreadsheet",
                data=clean_csv_bytes,
                file_name=Path(artifacts.clean_csv_path).name,
                mime="text/csv",
                use_container_width=True,
                key="dl_clean_csv",
            )
        else:
            st.button("Download Clean Spreadsheet", disabled=True, use_container_width=True, key="dl_clean_dis")

    with d2:
        if problem_xlsx_bytes is not None:
            st.download_button(
                label="Download Problem List Spreadsheet",
                data=problem_xlsx_bytes,
                file_name=Path(artifacts.problem_xlsx_path).name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_problem_xlsx",
            )
        elif problem_csv_bytes is not None:
            st.download_button(
                label="Download Problem List Spreadsheet",
                data=problem_csv_bytes,
                file_name=Path(artifacts.problem_csv_path).name,
                mime="text/csv",
                use_container_width=True,
                key="dl_problem_csv",
            )
        else:
            st.button("Download Problem List Spreadsheet", disabled=True, use_container_width=True, key="dl_prob_dis")

    with d3:
        if summary_txt_bytes is not None:
            st.download_button(
                label="Download Summary Report",
                data=summary_txt_bytes,
                file_name=Path(artifacts.summary_txt_path).name,
                mime="text/plain",
                use_container_width=True,
                key="dl_summary_txt",
            )
        else:
            st.button("Download Summary Report", disabled=True, use_container_width=True, key="dl_sum_dis")


def render_results_page() -> None:
    """Screen 3: Plain-English Results & Download Page."""
    artifacts: Optional[RunArtifacts] = st.session_state.get("artifacts")
    if not isinstance(artifacts, RunArtifacts):
        st.warning("No finished batch results are available right now.")
        if st.button("Go to Start & Upload", type="primary"):
            reset_to_start_page(clear_workspace=False)
            st.rerun()
        return

    st.title("Your Results Are Ready")
    if artifacts.stopped_early:
        st.warning(
            "This run was stopped early. Items already checked and saved are shown below."
        )
    else:
        st.success(f"Finished batch {scrub_text(artifacts.batch_id)} at {scrub_text(artifacts.finished_at)}.")

    # 4 Simple Boxes at the Top
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.metric(label="Total Items Checked", value=int(artifacts.total_checked))
    with m2:
        st.metric(label="Clean & Ready", value=int(artifacts.clean_count))
    with m3:
        st.metric(label="Needs Checking", value=int(artifacts.problem_count))
    with m4:
        st.metric(label="Files Created", value=int(artifacts.files_created_count))

    st.divider()

    # Two Easy Tabs: Clean & Ready vs. Needs Checking
    tab_clean, tab_check = st.tabs(["Clean & Ready", "Needs Checking"])

    with tab_clean:
        st.subheader("Clean & Ready")
        if artifacts.clean_rows:
            clean_df = pd.DataFrame(artifacts.clean_rows)
            for col in OUTPUT_COLUMNS:
                if col not in clean_df.columns:
                    clean_df[col] = ""
            clean_df = clean_df[OUTPUT_COLUMNS]
            st.dataframe(clean_df, use_container_width=True, hide_index=True)
        else:
            st.info("No items landed in Clean & Ready for this batch.")

    with tab_check:
        st.subheader("Needs Checking")
        if artifacts.problem_rows:
            problem_cols = OUTPUT_COLUMNS + ["Why It Was Flagged"]
            prob_df = pd.DataFrame(artifacts.problem_rows)
            for col in problem_cols:
                if col not in prob_df.columns:
                    prob_df[col] = ""
            prob_df = prob_df[problem_cols]
            st.dataframe(prob_df, use_container_width=True, hide_index=True)
        else:
            st.info("No problem items were flagged in this batch.")

    st.divider()

    # Download Buttons
    _render_download_buttons(artifacts)

    st.divider()

    # Bottom Action Box ("What Happens Next")
    st.subheader("What Happens Next")
    with st.container(border=True):
        if artifacts.routing_notes:
            for note in artifacts.routing_notes:
                st.markdown(f"- {scrub_text(note)}")
        else:
            st.markdown("- Clean & Ready items are separated from Needs Checking items.")
            st.markdown("- Review flagged items before sending them into live records.")

        if artifacts.reason_counts:
            st.markdown("**Top Reasons Items Were Flagged:**")
            for reason, count in sorted(
                artifacts.reason_counts.items(), key=lambda pair: (-pair[1], pair[0])
            )[:5]:
                st.markdown(f"- {scrub_text(reason)}: **{int(count)}**")

    st.divider()

    b_col1, b_col2 = st.columns(2)
    with b_col1:
        if st.button("Check Another File or Text", type="primary", use_container_width=True, key="btn_new_batch"):
            reset_to_start_page(clear_workspace=False)
            st.rerun()
    with b_col2:
        if st.button("Start Fresh & Clear Batch Folder", use_container_width=True, key="btn_clear_batch"):
            reset_to_start_page(clear_workspace=True)
            st.rerun()


# ---------------------------------------------------------------------------
# Application Entry Point
# ---------------------------------------------------------------------------

def main() -> None:
    """Main Streamlit application controller."""
    st.set_page_config(
        page_title=APP_TITLE,
        page_icon="📄",
        layout="wide",
        initial_sidebar_state="collapsed",
    )

    init_session_state()

    if st.session_state.get("last_error"):
        with st.expander("Technical Error Details (Safe View)", expanded=False):
            st.code(scrub_text(st.session_state["last_error"]), language="text")

    screen = st.session_state.get("screen", "start")
    if screen == "working":
        render_working_page()
    elif screen == "results":
        render_results_page()
    else:
        render_start_upload_page()


if __name__ == "__main__":
    main()

import streamlit as st

st.set_page_config(page_title="Test")
st.title("App Is Rendering")
st.write("If you see this, Streamlit UI works.")
