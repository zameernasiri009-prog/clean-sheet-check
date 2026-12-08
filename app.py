from __future__ import annotations

import hashlib
import json
import os
import re
import tempfile
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
from flask import Flask, Response, abort, render_template_string, request, send_file, url_for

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

BASE_WORKSPACE_ROOT = Path(tempfile.gettempdir()) / "smart_file_cleaner_batches"
BASE_WORKSPACE_ROOT.mkdir(parents=True, exist_ok=True)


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


BATCH_STORE: Dict[str, RunArtifacts] = {}


def scrub_text(value: Any) -> str:
    text = "" if value is None else str(value)
    cleaned = text
    for pattern in SECRET_PATTERNS:
        cleaned = pattern.sub("[REDACTED]", cleaned)
    return cleaned


def scrub_record(record: Dict[str, Any]) -> Dict[str, Any]:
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
    base = os.path.basename(name or "").strip()
    base = re.sub(r"[^A-Za-z0-9._-]", "_", base)
    base = re.sub(r"_+", "_", base).strip("._")
    return base[:120] if base else fallback


def create_batch_workspace(base_root: Path) -> Tuple[str, Path]:
    now = datetime.now()
    ms_suffix = f"{now.microsecond // 1000:03d}"
    short_id = uuid.uuid4().hex[:6]
    batch_id = f"batch_{now.strftime('%Y%m%d_%H%M%S')}_{ms_suffix}_{short_id}"
    batch_dir = base_root / batch_id
    (batch_dir / "originals").mkdir(parents=True, exist_ok=True)
    (batch_dir / "working").mkdir(parents=True, exist_ok=True)
    (batch_dir / "outputs").mkdir(parents=True, exist_ok=True)
    return batch_id, batch_dir


def save_uploaded_bytes(raw_name: str, data: bytes, originals_dir: Path, index: int) -> Tuple[Path, str]:
    safe_name = f"{index:02d}_{sanitize_filename(raw_name)}"
    dest_path = originals_dir / safe_name
    with open(dest_path, "wb") as handle:
        handle.write(data)
    try:
        os.chmod(dest_path, 0o444)
    except OSError:
        pass
    return dest_path, raw_name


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

    normalized_keys: Dict[str, Any] = {}
    for col_idx, (raw_key, raw_val) in enumerate(raw_dict.items()):
        clean_k = _clean_header(raw_key, col_idx)
        normalized_keys[clean_k] = raw_val

    for target_col, aliases in alias_map.items():
        for alias in aliases:
            if alias in normalized_keys:
                matched_val = normalized_keys[alias]
                if matched_val is not None and str(matched_val).strip() != "" and str(matched_val).strip().lower() != "nan":
                    row[target_col] = scrub_text(str(matched_val).strip())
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
    try:
        from pypdf import PdfReader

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
        import pdfplumber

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
                    row_dict = {str(col_name): ("" if pd.isna(cell_val) else cell_val) for col_name, cell_val in series.items()}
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
                        row_dict = {str(col_name): ("" if pd.isna(cell_val) else cell_val) for col_name, cell_val in series.items()}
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
    cleaned: Dict[str, Any] = {}
    for col in OUTPUT_COLUMNS:
        raw_val = row.get(col, "")
        text = "" if raw_val is None else str(raw_val)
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


def _build_duplicate_hashes(row: Dict[str, Any]) -> List[str]:
    """Build identity keys so repeated records (even if optional fields differ) are caught."""
    email_val = str(row.get("email", "")).strip().lower()
    phone_digits = re.sub(r"\D", "", str(row.get("phone", "")).strip())
    order_val = str(row.get("order_id", "")).strip().lower()
    invoice_val = str(row.get("invoice_number", "")).strip().lower()
    name_val = re.sub(r"\s+", " ", str(row.get("full_name", "")).strip().lower())

    candidate_keys: List[str] = []
    if email_val:
        candidate_keys.append(f"email:{email_val}")
    if len(phone_digits) >= 7:
        candidate_keys.append(f"phone:{phone_digits}")
    if order_val:
        candidate_keys.append(f"order:{order_val}")
    if invoice_val:
        candidate_keys.append(f"invoice:{invoice_val}")
    if name_val and (email_val or len(phone_digits) >= 7):
        contact_id = email_val or phone_digits
        candidate_keys.append(f"name_contact:{name_val}|{contact_id}")
    elif name_val:
        candidate_keys.append(f"name:{name_val}")

    return [
        hashlib.sha256(k.encode("utf-8")).hexdigest()
        for k in dict.fromkeys(candidate_keys)
    ]


def validate_and_split_rows(
    rows: List[Dict[str, Any]],
    preset: str,
    check_duplicates: bool,
    check_numbers_dates: bool,
    cancel_flag: Optional[Callable[[], bool]] = None,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, int]]:
    clean_rows: List[Dict[str, Any]] = []
    problem_rows: List[Dict[str, Any]] = []
    reason_counts: Dict[str, int] = {}

    required_cols = PRESET_REQUIRED_FIELDS.get(preset, ["record_title"])
    seen_hashes: set[str] = set()
    email_re = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

    def add_reason(reasons_list: List[str], label: str) -> None:
        if label not in reasons_list:
            reasons_list.append(label)
        reason_counts[label] = reason_counts.get(label, 0) + 1

    for row in rows:
        if _is_cancelled(cancel_flag):
            break

        reasons: List[str] = []

        for req in required_cols:
            if not str(row.get(req, "")).strip():
                friendly = req.replace("_", " ")
                add_reason(reasons, f"Missing {friendly}")

        email_val = str(row.get("email", "")).strip()
        if email_val and not email_re.match(email_val):
            add_reason(reasons, "Email address looks incomplete or wrong")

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

        row_hashes = _build_duplicate_hashes(row) if check_duplicates else []
        is_duplicate = False
        if check_duplicates and row_hashes:
            if any(h in seen_hashes for h in row_hashes):
                is_duplicate = True
                add_reason(reasons, "Repeated entry (duplicate)")

        # A row goes to EITHER problem_rows OR clean_rows — never both.
        if reasons:
            flagged = dict(row)
            flagged["Why It Was Flagged"] = " | ".join(reasons)
            problem_rows.append(flagged)
            # Only register non-duplicate rows into seen_hashes so the first clean record
            # anchors uniqueness while repeated occurrences are caught as duplicates.
            if check_duplicates and not is_duplicate and row_hashes:
                seen_hashes.update(row_hashes)
        else:
            clean_rows.append(dict(row))
            if check_duplicates and row_hashes:
                seen_hashes.update(row_hashes)

    return clean_rows, problem_rows, reason_counts


def write_batch_outputs(
    artifacts: RunArtifacts,
    preset: str,
    create_summary_report: bool,
) -> RunArtifacts:
    out_dir = Path(artifacts.batch_dir) / "outputs"
    out_dir.mkdir(parents=True, exist_ok=True)
    batch_id = artifacts.batch_id

    clean_df = pd.DataFrame(artifacts.clean_rows)
    if clean_df.empty:
        clean_df = pd.DataFrame(columns=OUTPUT_COLUMNS)
    else:
        for col_name in OUTPUT_COLUMNS:
            if col_name not in clean_df.columns:
                clean_df[col_name] = ""
        clean_df = clean_df[OUTPUT_COLUMNS]

    problem_cols = OUTPUT_COLUMNS + ["Why It Was Flagged"]
    problem_df = pd.DataFrame(artifacts.problem_rows)
    if problem_df.empty:
        problem_df = pd.DataFrame(columns=problem_cols)
    else:
        for col_name in problem_cols:
            if col_name not in problem_df.columns:
                problem_df[col_name] = ""
        problem_df = problem_df[problem_cols]

    clean_label = re.sub(r"\s+", " ", scrub_text(preset)).strip()
    summary_rows = [
        {"Metric": "Batch ID", "Value": scrub_text(batch_id)},
        {"Metric": "Checked Category", "Value": clean_label},
        {"Metric": "Total Items Checked", "Value": artifacts.total_checked},
        {"Metric": "Clean & Ready", "Value": artifacts.clean_count},
        {"Metric": "Needs Checking", "Value": artifacts.problem_count},
        {"Metric": "Stopped Early", "Value": "Yes" if artifacts.stopped_early else "No"},
    ]
    for reason, cnt in sorted(artifacts.reason_counts.items(), key=lambda pair: (-pair[1], pair[0])):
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
            f"  - {scrub_text(reason)}: {count}"
            for reason, count in sorted(artifacts.reason_counts.items(), key=lambda pair: (-pair[1], pair[0]))
        ] or ["  - None recorded"]

        routing_lines = [f"  - {scrub_text(note)}" for note in artifacts.routing_notes] or [
            "  - Clean & Ready items saved to clean spreadsheet; Needs Checking held for review."
        ]

        report_body = "\n".join(
            [
                "SMART FILE & DOCUMENT CLEANER — SUMMARY REPORT",
                "=" * 52,
                f"Batch ID           : {scrub_text(batch_id)}",
                f"Checked Category   : {clean_label}",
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
    uploaded_payloads: List[Tuple[str, bytes]],
    pasted_text: str,
    check_duplicates: bool,
    check_numbers_dates: bool,
    create_summary_report: bool,
    progress_callback: Optional[Callable[[int, str], None]] = None,
    cancel_flag: Optional[Callable[[], bool]] = None,
) -> RunArtifacts:
    base_root = BASE_WORKSPACE_ROOT
    base_root.mkdir(parents=True, exist_ok=True)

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

    if progress_callback:
        progress_callback(1, PROGRESS_STEPS[0][1])

    saved_files: List[Tuple[Path, str]] = []
    file_problem_items: List[FlaggedItem] = []
    for idx, (orig_name, raw_bytes) in enumerate(uploaded_payloads or [], start=1):
        if _is_cancelled(cancel_flag):
            artifacts.stopped_early = True
            break
        try:
            s_path, safe_orig = save_uploaded_bytes(orig_name, raw_bytes, batch_dir / "originals", idx)
            saved_files.append((s_path, safe_orig))
        except Exception as exc:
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

    if progress_callback:
        progress_callback(2, PROGRESS_STEPS[1][1])

    normalized_rows: List[Dict[str, Any]] = []
    for item_row in extracted_rows:
        if _is_cancelled(cancel_flag):
            artifacts.stopped_early = True
            break
        normalized_rows.append(normalize_row(item_row))

    log_stage("Stages C-D", f"Organized and formatted {len(normalized_rows)} item(s) without inventing data.")

    if progress_callback:
        progress_callback(3, PROGRESS_STEPS[2][1])

    if progress_callback:
        progress_callback(4, PROGRESS_STEPS[3][1])

    clean_rows, flagged_rows, reason_counts = validate_and_split_rows(
        rows=normalized_rows,
        preset=preset,
        check_duplicates=check_duplicates,
        check_numbers_dates=check_numbers_dates,
        cancel_flag=cancel_flag,
    )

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

    if progress_callback:
        progress_callback(5, PROGRESS_STEPS[4][1])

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

    if progress_callback:
        progress_callback(7, PROGRESS_STEPS[6][1])

    artifacts.finished_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    artifacts = write_batch_outputs(
        artifacts=artifacts,
        preset=preset,
        create_summary_report=create_summary_report,
    )
    log_stage("Stages H-J", f"Saved {artifacts.files_created_count} sanitized output file(s) for batch {batch_id}.")

    BATCH_STORE[batch_id] = artifacts
    return artifacts


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

HTML_PAGE = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>{{ app_title }}</title>
  <style>
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 16px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      background: #f5f7fa;
      color: #161b22;
      line-height: 1.45;
    }
    .wrap {
      max-width: 980px;
      margin: 0 auto;
    }
    .card {
      background: #ffffff;
      border: 1px solid #d8dee4;
      border-radius: 12px;
      padding: 18px;
      margin-bottom: 16px;
    }
    h1 { margin: 0 0 6px 0; font-size: 1.55rem; }
    h2 { margin: 0 0 10px 0; font-size: 1.15rem; }
    .sub { color: #57606a; margin: 0; font-size: 0.96rem; }
    label { display: block; font-weight: 600; margin: 12px 0 6px 0; }
    select, textarea, input[type="file"] {
      width: 100%;
      padding: 10px 12px;
      border: 1px solid #c5cdd6;
      border-radius: 8px;
      font-size: 1rem;
      background: #ffffff;
      color: #161b22;
    }
    textarea { min-height: 120px; resize: vertical; }
    .checks { margin-top: 10px; display: grid; gap: 8px; }
    .check-row { display: flex; align-items: center; gap: 8px; font-weight: 500; margin: 0; }
    .btn {
      display: inline-block;
      margin-top: 16px;
      padding: 12px 18px;
      border: none;
      border-radius: 8px;
      background: #0969da;
      color: #ffffff;
      font-size: 1rem;
      font-weight: 600;
      text-decoration: none;
      cursor: pointer;
      width: 100%;
      text-align: center;
    }
    .btn-secondary {
      background: #eef2f6;
      color: #161b22;
      border: 1px solid #c5cdd6;
    }
    .grid-4 {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px;
    }
    @media (min-width: 680px) {
      .grid-4 { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    }
    .metric {
      background: #f6f8fa;
      border: 1px solid #d8dee4;
      border-radius: 10px;
      padding: 12px;
    }
    .metric-val { font-size: 1.4rem; font-weight: 700; margin-top: 4px; }
    .metric-lbl { font-size: 0.85rem; color: #57606a; }
    .dl-grid {
      display: grid;
      grid-template-columns: 1fr;
      gap: 10px;
    }
    @media (min-width: 680px) {
      .dl-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); }
    }
    .table-wrap {
      width: 100%;
      max-width: 100%;
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
      border: 1px solid #d8dee4;
      border-radius: 8px;
      background: #ffffff;
    }
    table {
      width: 100%;
      min-width: 720px;
      border-collapse: collapse;
      table-layout: auto;
      font-size: 0.88rem;
    }
    th, td {
      padding: 8px 12px;
      border-bottom: 1px solid #e6ebf0;
      border-right: 1px solid #f0f3f6;
      text-align: left;
      white-space: nowrap;
      vertical-align: top;
    }
    th:last-child, td:last-child { border-right: none; }
    th {
      background: #f6f8fa;
      font-weight: 600;
      position: static;
      z-index: 1;
    }
    @media (max-width: 600px) {
      body { padding: 10px; }
      .card { padding: 14px; }
      table { min-width: 640px; font-size: 0.82rem; }
      th, td { padding: 7px 9px; }
    }
    .alert-err {
      background: #ffebe9;
      border: 1px solid #ff8182;
      color: #82071e;
      padding: 12px;
      border-radius: 8px;
      margin-bottom: 14px;
    }
    .alert-ok {
      background: #dafbe1;
      border: 1px solid #4ac26b;
      color: #116329;
      padding: 12px;
      border-radius: 8px;
      margin-bottom: 14px;
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="card">
      <h1>{{ app_title }}</h1>
      <p class="sub">{{ app_subtitle }}</p>
    </div>

    {% if error_msg %}
      <div class="alert-err">{{ error_msg }}</div>
    {% endif %}

    {% if artifacts %}
      <div class="card">
        <div class="alert-ok">
          Finished batch <strong>{{ artifacts.batch_id }}</strong> at {{ artifacts.finished_at }}.
        </div>
        <div class="grid-4">
          <div class="metric"><div class="metric-lbl">Total Items Checked</div><div class="metric-val">{{ artifacts.total_checked }}</div></div>
          <div class="metric"><div class="metric-lbl">Clean &amp; Ready</div><div class="metric-val">{{ artifacts.clean_count }}</div></div>
          <div class="metric"><div class="metric-lbl">Needs Checking</div><div class="metric-val">{{ artifacts.problem_count }}</div></div>
          <div class="metric"><div class="metric-lbl">Files Created</div><div class="metric-val">{{ artifacts.files_created_count }}</div></div>
        </div>
      </div>

      <div class="card">
        <h2>Download Your Files</h2>
        <div class="dl-grid">
          {% if artifacts.clean_xlsx_path %}
            <a class="btn" href="{{ url_for('download_file', batch_id=artifacts.batch_id, kind='clean_xlsx') }}">Download Clean Spreadsheet (.xlsx)</a>
          {% endif %}
          {% if artifacts.problem_xlsx_path %}
            <a class="btn btn-secondary" href="{{ url_for('download_file', batch_id=artifacts.batch_id, kind='problem_xlsx') }}">Download Problem List (.xlsx)</a>
          {% endif %}
          {% if artifacts.summary_txt_path %}
            <a class="btn btn-secondary" href="{{ url_for('download_file', batch_id=artifacts.batch_id, kind='summary_txt') }}">Download Summary Report (.txt)</a>
          {% endif %}
        </div>
      </div>

      <div class="card">
        <h2>Clean &amp; Ready ({{ artifacts.clean_count }})</h2>
        {% if artifacts.clean_rows %}
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  {% for col in output_columns %}
                    <th>{{ col }}</th>
                  {% endfor %}
                </tr>
              </thead>
              <tbody>
                {% for r in artifacts.clean_rows %}
                  <tr>
                    {% for col in output_columns %}
                      <td>{{ r.get(col, "") }}</td>
                    {% endfor %}
                  </tr>
                {% endfor %}
              </tbody>
            </table>
          </div>
        {% else %}
          <p class="sub">No items landed in Clean &amp; Ready for this batch.</p>
        {% endif %}
      </div>

      <div class="card">
        <h2>Needs Checking ({{ artifacts.problem_count }})</h2>
        {% if artifacts.problem_rows %}
          <div class="table-wrap">
            <table>
              <thead>
                <tr>
                  {% for col in problem_columns %}
                    <th>{{ col }}</th>
                  {% endfor %}
                </tr>
              </thead>
              <tbody>
                {% for r in artifacts.problem_rows %}
                  <tr>
                    {% for col in problem_columns %}
                      <td>{{ r.get(col, "") }}</td>
                    {% endfor %}
                  </tr>
                {% endfor %}
              </tbody>
            </table>
          </div>
        {% else %}
          <p class="sub">No problem items were flagged in this batch.</p>
        {% endif %}
      </div>

      <div class="card">
        <h2>What Happens Next</h2>
        <ul>
          {% for note in artifacts.routing_notes %}
            <li>{{ note }}</li>
          {% endfor %}
        </ul>
        <a class="btn btn-secondary" href="{{ url_for('home') }}">Check Another File or Text</a>
      </div>
    {% else %}
      <form class="card" method="post" action="{{ url_for('run_clean') }}" enctype="multipart/form-data">
        <h2>Step 1: Choose What You Are Checking</h2>
        <label for="preset">Pick the type of information in your files or text</label>
        <select id="preset" name="preset">
          {% for opt in preset_options %}
            <option value="{{ opt }}" {% if opt == selected_preset %}selected{% endif %}>{{ opt }}</option>
          {% endfor %}
        </select>

        <h2>Step 2: Add Your Files or Text</h2>
        <label for="files">Upload .csv, .xlsx, .pdf, or .txt files</label>
        <input id="files" name="files" type="file" accept=".csv,.xlsx,.pdf,.txt" multiple />

        <label for="pasted_text">Or paste notes, messages, or lines of text here</label>
        <textarea id="pasted_text" name="pasted_text" placeholder="Example: Ali Karim, +992 900 11 22 33, ali@example.com, 150, 2026-12-08">{{ pasted_text }}</textarea>

        <h2>Step 3: Choose Extra Checks (Optional)</h2>
        <div class="checks">
          <label class="check-row">
            <input type="checkbox" name="check_duplicates" value="1" {% if check_duplicates %}checked{% endif %} />
            Check for repeated entries (duplicates)
          </label>
          <label class="check-row">
            <input type="checkbox" name="check_numbers_dates" value="1" {% if check_numbers_dates %}checked{% endif %} />
            Check for missing or strange numbers/dates
          </label>
          <label class="check-row">
            <input type="checkbox" name="create_summary_report" value="1" {% if create_summary_report %}checked{% endif %} />
            Create a summary report at the end
          </label>
        </div>

        <button class="btn" type="submit">Start Check &amp; Clean</button>
      </form>
    {% endif %}
  </div>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def home() -> str:
    return render_template_string(
        HTML_PAGE,
        app_title=APP_TITLE,
        app_subtitle=APP_SUBTITLE,
        preset_options=PRESET_OPTIONS,
        selected_preset=PRESET_OPTIONS[0],
        pasted_text="",
        check_duplicates=True,
        check_numbers_dates=True,
        create_summary_report=True,
        artifacts=None,
        error_msg="",
        output_columns=OUTPUT_COLUMNS,
        problem_columns=OUTPUT_COLUMNS + ["Why It Was Flagged"],
    )


@app.route("/run", methods=["POST"])
def run_clean() -> str:
    preset = request.form.get("preset", PRESET_OPTIONS[0])
    if preset not in PRESET_OPTIONS:
        preset = PRESET_OPTIONS[0]

    pasted_text = request.form.get("pasted_text", "")
    check_duplicates = request.form.get("check_duplicates") == "1"
    check_numbers_dates = request.form.get("check_numbers_dates") == "1"
    create_summary_report = request.form.get("create_summary_report") == "1"

    uploaded_payloads: List[Tuple[str, bytes]] = []
    for f_storage in request.files.getlist("files"):
        if f_storage and f_storage.filename:
            uploaded_payloads.append((f_storage.filename, f_storage.read()))

    if not uploaded_payloads and not pasted_text.strip():
        return render_template_string(
            HTML_PAGE,
            app_title=APP_TITLE,
            app_subtitle=APP_SUBTITLE,
            preset_options=PRESET_OPTIONS,
            selected_preset=preset,
            pasted_text=pasted_text,
            check_duplicates=check_duplicates,
            check_numbers_dates=check_numbers_dates,
            create_summary_report=create_summary_report,
            artifacts=None,
            error_msg="Add at least one file (.csv, .xlsx, .pdf, .txt) or paste text before starting.",
            output_columns=OUTPUT_COLUMNS,
            problem_columns=OUTPUT_COLUMNS + ["Why It Was Flagged"],
        )

    try:
        artifacts = run_full_pipeline(
            preset=preset,
            uploaded_payloads=uploaded_payloads,
            pasted_text=pasted_text,
            check_duplicates=check_duplicates,
            check_numbers_dates=check_numbers_dates,
            create_summary_report=create_summary_report,
        )
        return render_template_string(
            HTML_PAGE,
            app_title=APP_TITLE,
            app_subtitle=APP_SUBTITLE,
            preset_options=PRESET_OPTIONS,
            selected_preset=preset,
            pasted_text="",
            check_duplicates=check_duplicates,
            check_numbers_dates=check_numbers_dates,
            create_summary_report=create_summary_report,
            artifacts=artifacts,
            error_msg="",
            output_columns=OUTPUT_COLUMNS,
            problem_columns=OUTPUT_COLUMNS + ["Why It Was Flagged"],
        )
    except Exception as exc:
        return render_template_string(
            HTML_PAGE,
            app_title=APP_TITLE,
            app_subtitle=APP_SUBTITLE,
            preset_options=PRESET_OPTIONS,
            selected_preset=preset,
            pasted_text=pasted_text,
            check_duplicates=check_duplicates,
            check_numbers_dates=check_numbers_dates,
            create_summary_report=create_summary_report,
            artifacts=None,
            error_msg=f"Something unexpected happened while checking your files: {scrub_text(exc)}",
            output_columns=OUTPUT_COLUMNS,
            problem_columns=OUTPUT_COLUMNS + ["Why It Was Flagged"],
        )


@app.route("/download/<batch_id>/<kind>", methods=["GET"])
def download_file(batch_id: str, kind: str) -> Response:
    artifacts = BATCH_STORE.get(batch_id)
    if not isinstance(artifacts, RunArtifacts):
        abort(404)

    kind_map = {
        "clean_xlsx": (artifacts.clean_xlsx_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        "clean_csv": (artifacts.clean_csv_path, "text/csv"),
        "problem_xlsx": (artifacts.problem_xlsx_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        "problem_csv": (artifacts.problem_csv_path, "text/csv"),
        "summary_txt": (artifacts.summary_txt_path, "text/plain"),
    }
    target = kind_map.get(kind)
    if not target or not target[0]:
        abort(404)

    p = Path(target[0]).resolve()
    base_resolved = BASE_WORKSPACE_ROOT.resolve()
    if base_resolved not in p.parents or not p.is_file():
        abort(404)

    return send_file(p, mimetype=target[1], as_attachment=True, download_name=p.name)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
