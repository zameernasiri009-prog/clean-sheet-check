"""
config.py - Part 1 of 2
Smart File & Document Cleaner (Central Configuration & Plain-English Constants)

Covers:
- Application identity & plain-English labels (zero confusing tech jargon)
- Preset profiles: Customer & Lead List, Orders & Bills, Invoices & Payments, General Records
- Required fields, column aliases, and validation thresholds per preset
- Batch workspace & output file naming rules (safe on Render & local runs)
"""

from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Tuple


# ---------------------------------------------------------------------------
# 1. Plain-English Vocabulary Map (UI, Logs, Reports, Errors)
# ---------------------------------------------------------------------------

PLAIN_ENGLISH_TERMS: Dict[str, str] = {
    "run_pipeline": "Start Check & Clean",
    "ingest": "Load Files",
    "extract_normalize": "Read & Organize",
    "validate_quarantine": "Check Rules & Separate Problems",
    "clean_data": "Clean & Ready",
    "review_queue": "Needs Checking",
    "route_outputs": "What Happens Next",
    "schema": "Required Information",
    "exception_log": "Why It Was Flagged",
    "batch_workspace": "Safe Batch Folder",
}

APP_TITLE: str = "Smart File & Document Cleaner"
APP_SUBTITLE: str = (
    "Upload your files or paste text. We organize the details, check for "
    "mistakes, save clean sheets, and set aside anything that needs a human look."
)
APP_ICON: str = "📄"


# ---------------------------------------------------------------------------
# 2. Presets, Supported Formats & Progress Steps
# ---------------------------------------------------------------------------

PRESET_OPTIONS: List[str] = [
    "Customer & Lead List",
    "Orders & Bills",
    "Invoices & Payments",
    "General Records",
]

SUPPORTED_EXTENSIONS: Tuple[str, ...] = (".csv", ".xlsx", ".pdf", ".txt")

ENCODING_FALLBACKS: Tuple[str, ...] = (
    "utf-8",
    "utf-8-sig",
    "cp1251",
    "cp1252",
    "latin-1",
)

DATE_INPUT_FORMATS: Tuple[str, ...] = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%m/%d/%Y",
    "%d.%m.%Y",
    "%Y.%m.%d",
    "%b %d, %Y",
    "%B %d, %Y",
)

PROGRESS_STEPS: List[Tuple[str, str]] = [
    ("1/7", "Reading your files safely..."),
    ("2/7", "Pulling out and organizing the details..."),
    ("3/7", "Checking every line against your rules..."),
    ("4/7", "Separating clean lines from problem lines..."),
    ("5/7", "Building your spreadsheets..."),
    ("6/7", "Writing your summary report..."),
    ("7/7", "Saving and sending your results..."),
]


# ---------------------------------------------------------------------------
# 3. Canonical Columns & Field Aliases
# ---------------------------------------------------------------------------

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

PROBLEM_EXTRA_COLUMN: str = "Why It Was Flagged"

PROBLEM_OUTPUT_COLUMNS: List[str] = OUTPUT_COLUMNS + [PROBLEM_EXTRA_COLUMN]

COLUMN_ALIASES: Dict[str, List[str]] = {
    "full_name": [
        "full_name",
        "name",
        "customer_name",
        "lead_name",
        "client",
        "client_name",
        "contact_name",
        "person",
    ],
    "email": [
        "email",
        "e_mail",
        "email_address",
        "mail",
        "work_email",
    ],
    "phone": [
        "phone",
        "mobile",
        "phone_number",
        "cell",
        "cell_phone",
        "telephone",
        "tel",
        "whatsapp",
    ],
    "contact_value": [
        "contact_value",
        "contact",
        "phone",
        "email",
        "mobile",
    ],
    "order_id": [
        "order_id",
        "order",
        "order_no",
        "order_number",
        "order_code",
        "id",
    ],
    "invoice_number": [
        "invoice_number",
        "invoice",
        "invoice_no",
        "invoice_id",
        "bill_no",
        "bill_number",
        "receipt",
        "receipt_no",
    ],
    "amount": [
        "amount",
        "total",
        "total_amount",
        "price",
        "cost",
        "sum",
        "value",
        "balance",
        "payment",
    ],
    "currency": [
        "currency",
        "curr",
        "ccy",
    ],
    "date": [
        "date",
        "order_date",
        "invoice_date",
        "payment_date",
        "created_at",
        "entry_date",
        "day",
    ],
    "record_title": [
        "record_title",
        "title",
        "subject",
        "item",
        "item_name",
        "description",
        "full_name",
        "order_id",
        "invoice_number",
    ],
    "notes": [
        "notes",
        "note",
        "comment",
        "comments",
        "remark",
        "remarks",
        "details",
        "info",
    ],
}


# ---------------------------------------------------------------------------
# 4. Preset Rule Dataclass & Preset Definitions
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class PresetRuleSet:
    name: str
    plain_description: str
    required_fields: Tuple[str, ...]
    require_positive_or_non_negative_amount: bool = False
    require_amount_when_checked: bool = False
    require_date_when_checked: bool = False
    min_valid_year: int = 1990
    max_valid_year: int = 2100
    default_routing_mode: str = "hold_problems_for_review"
    extra_notes: Tuple[str, ...] = field(default_factory=tuple)


PRESET_RULES: Dict[str, PresetRuleSet] = {
    "Customer & Lead List": PresetRuleSet(
        name="Customer & Lead List",
        plain_description="Checks names, contact details (phone or email), duplicates, and missing fields.",
        required_fields=("full_name", "contact_value"),
        require_positive_or_non_negative_amount=True,
        require_amount_when_checked=False,
        require_date_when_checked=False,
        default_routing_mode="hold_problems_for_review",
        extra_notes=(
            "Clean contacts are ready for outreach or CRM import.",
            "Flagged contacts stay in Needs Checking so missing phones, emails, or duplicates are reviewed first.",
        ),
    ),
    "Orders & Bills": PresetRuleSet(
        name="Orders & Bills",
        plain_description="Checks order IDs, amounts, dates, duplicates, and negative or unclear totals.",
        required_fields=("order_id", "amount"),
        require_positive_or_non_negative_amount=True,
        require_amount_when_checked=True,
        require_date_when_checked=False,
        default_routing_mode="hold_problems_for_review",
        extra_notes=(
            "Clean orders are ready for fulfillment or order tracking.",
            "Orders with missing IDs, bad amounts, or duplicates are held for review.",
        ),
    ),
    "Invoices & Payments": PresetRuleSet(
        name="Invoices & Payments",
        plain_description="Checks invoice numbers, amounts, dates, duplicates, and payment figures.",
        required_fields=("invoice_number", "amount", "date"),
        require_positive_or_non_negative_amount=True,
        require_amount_when_checked=True,
        require_date_when_checked=True,
        default_routing_mode="hold_problems_for_review",
        extra_notes=(
            "Clean invoices/payments are ready for accounting or spreadsheet import.",
            "Any invoice with missing date/amount/number or strange values is held for checking.",
        ),
    ),
    "General Records": PresetRuleSet(
        name="General Records",
        plain_description="General-purpose check for pasted notes, spreadsheets, PDFs, and text lines.",
        required_fields=("record_title",),
        require_positive_or_non_negative_amount=True,
        require_amount_when_checked=False,
        require_date_when_checked=False,
        default_routing_mode="hold_problems_for_review",
        extra_notes=(
            "Clean records are organized into standard columns ready to download.",
            "Unclear or repeated lines are separated into Needs Checking.",
        ),
    ),
}



# ---------------------------------------------------------------------------
# 5. Workspace, File Naming & Runtime Limits (Render & Local Safe)
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class AppSettings:
    app_title: str = APP_TITLE
    app_subtitle: str = APP_SUBTITLE
    app_icon: str = APP_ICON
    base_batch_root: Path = field(
        default_factory=lambda: Path(
            os.environ.get(
                "SMART_CLEANER_BATCH_DIR",
                str(Path(tempfile.gettempdir()) / "smart_file_cleaner_batches"),
            )
        )
    )
    max_file_size_mb: int = 25
    max_rows_per_file: int = 50_000
    max_pasted_chars: int = 250_000
    extraction_retries: int = 2
    extraction_retry_delay_sec: float = 0.25
    clean_sheet_name: str = "Clean_Ready"
    problem_sheet_name: str = "Needs_Checking"
    summary_sheet_name: str = "Summary"


DEFAULT_SETTINGS = AppSettings()


def get_preset_ruleset(preset_name: str) -> PresetRuleSet:
    """Return the PresetRuleSet for a given preset name, falling back safely."""
    if preset_name in PRESET_RULES:
        return PRESET_RULES[preset_name]
    return PRESET_RULES["General Records"]


def build_output_filenames(batch_id: str) -> Dict[str, str]:
    """Return standardized output file names for a given batch_id."""
    safe_batch = (batch_id or "batch_unknown").strip()
    return {
        "clean_xlsx": f"clean_ready_{safe_batch}.xlsx",
        "clean_csv": f"clean_ready_{safe_batch}.csv",
        "problem_xlsx": f"needs_checking_{safe_batch}.xlsx",
        "problem_csv": f"needs_checking_{safe_batch}.csv",
        "summary_txt": f"summary_report_{safe_batch}.txt",
        "activity_json": f"activity_log_{safe_batch}.json",
    }
