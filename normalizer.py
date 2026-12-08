"""
normalizer.py - Part 1 of 2
Smart File & Document Cleaner (Safe Formatting & Field Normalizer — Stage D)

Covers:
- Trimming extra whitespace and cleaning control characters
- Standardizing email casing, phone digits/plus formatting, currency labels,
  clean numeric amounts, and dates (YYYY-MM-DD when clear)
- Never fabricating or guessing missing required values
"""

from __future__ import annotations

import re
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional

from config import DATE_INPUT_FORMATS, OUTPUT_COLUMNS
from models import ExtractedRecord
from security_sanitizer import scrub_text


CURRENCY_ALIASES: Dict[str, str] = {
    "$": "USD",
    "usd": "USD",
    "€": "EUR",
    "eur": "EUR",
    "£": "GBP",
    "gbp": "GBP",
    "¥": "JPY",
    "jpy": "JPY",
    "tjs": "TJS",
    "somoni": "TJS",
    "rub": "RUB",
}


def clean_whitespace(text: Any) -> str:
    """Collapse repeated spaces/tabs/newlines into single spaces and strip edges."""
    if text is None:
        return ""
    cleaned = scrub_text(str(text))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def normalize_email(raw_email: str) -> str:
    """Trim and lowercase an email string without altering its local/domain parts."""
    val = clean_whitespace(raw_email).lower()
    val = val.strip(".,;:")
    return val


def normalize_phone(raw_phone: str) -> str:
    """Clean phone formatting while keeping leading '+' if present and readable."""
    val = clean_whitespace(raw_phone)
    if not val:
        return ""
    has_plus = val.lstrip().startswith("+")
    digits_only = re.sub(r"\D", "", val)
    if not digits_only:
        return val
    return f"+{digits_only}" if has_plus else digits_only


def normalize_currency(raw_currency: str, raw_amount_text: str = "") -> str:
    """Normalize currency symbols/codes into clean uppercase codes when recognizable."""
    candidate = clean_whitespace(raw_currency)
    if not candidate and raw_amount_text:
        m = re.search(
            r"(?i)(?:[$€£¥]|somoni|tjs|usd|eur|gbp|jpy|rub)",
            clean_whitespace(raw_amount_text),
        )
        if m:
            candidate = m.group(0)

    if not candidate:
        return ""

    key = candidate.lower().strip()
    if key in CURRENCY_ALIASES:
        return CURRENCY_ALIASES[key]
    return candidate.upper()[:10]


def normalize_amount(raw_amount: str) -> str:
    """Normalize numeric amounts into clean string representation when parsable."""
    val = clean_whitespace(raw_amount)
    if not val:
        return ""

    # Strip currency words/symbols while keeping sign, digits, commas, and decimal point
    stripped = re.sub(
        r"(?i)(?:somoni|tjs|usd|eur|gbp|jpy|rub|[$€£¥])",
        "",
        val,
    ).strip()
    stripped = stripped.replace(" ", "")

    # Handle comma decimal vs thousands separator safely
    if "," in stripped and "." not in stripped:
        parts = stripped.split(",")
        if len(parts) == 2 and 1 <= len(parts[1]) <= 2:
            stripped = f"{parts[0]}.{parts[1]}"
        else:
            stripped = stripped.replace(",", "")
    else:
        stripped = stripped.replace(",", "")

    try:
        num = float(stripped)
        if num != num or num in (float("inf"), float("-inf")):
            return val
        if num.is_integer():
            return str(int(num))
        formatted = f"{num:.2f}".rstrip("0").rstrip(".")
        return formatted
    except ValueError:
        # Leave unparseable amount text as-is so validator flags it clearly
        return val


def normalize_date(raw_date: str) -> str:
    """Parse common date formats into YYYY-MM-DD when valid; preserve raw text if unclear."""
    val = clean_whitespace(raw_date)
    if not val:
        return ""

    for fmt in DATE_INPUT_FORMATS:
        try:
            dt = datetime.strptime(val, fmt)
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            continue

    return val
 

# ---------------------------------------------------------------------------
# 2. Record Normalization & Stage D Orchestrator
# ---------------------------------------------------------------------------

def normalize_identifier(raw_id: str) -> str:
    """Clean IDs/invoice numbers without altering their actual values."""
    val = clean_whitespace(raw_id)
    return val.upper() if val and len(val) <= 24 and re.fullmatch(r"[A-Za-z0-9_#-]+", val) else val


def normalize_record_fields(record: ExtractedRecord) -> Dict[str, str]:
    """Normalize an ExtractedRecord into a clean canonical dictionary without inventing data."""
    src = record.canonical_fields or {}
    out: Dict[str, str] = {col: "" for col in OUTPUT_COLUMNS}

    out["source_file"] = clean_whitespace(src.get("source_file") or record.source_file)
    out["source_row"] = clean_whitespace(src.get("source_row") or record.source_row)

    raw_name = clean_whitespace(src.get("full_name", ""))
    out["full_name"] = raw_name

    out["email"] = normalize_email(src.get("email", ""))
    out["phone"] = normalize_phone(src.get("phone", ""))

    raw_contact = clean_whitespace(src.get("contact_value", ""))
    if raw_contact:
        if "@" in raw_contact:
            out["contact_value"] = normalize_email(raw_contact)
        elif re.fullmatch(r"[+\d\s\-().]{6,22}", raw_contact):
            out["contact_value"] = normalize_phone(raw_contact)
        else:
            out["contact_value"] = raw_contact
    else:
        out["contact_value"] = out["phone"] or out["email"]

    out["order_id"] = normalize_identifier(src.get("order_id", ""))
    out["invoice_number"] = normalize_identifier(src.get("invoice_number", ""))

    raw_amount = clean_whitespace(src.get("amount", ""))
    out["amount"] = normalize_amount(raw_amount)
    out["currency"] = normalize_currency(src.get("currency", ""), raw_amount_text=raw_amount)
    out["date"] = normalize_date(src.get("date", ""))
    out["notes"] = clean_whitespace(src.get("notes", ""))

    raw_title = clean_whitespace(src.get("record_title", ""))
    if raw_title:
        out["record_title"] = raw_title
    else:
        out["record_title"] = (
            out["full_name"]
            or out["order_id"]
            or out["invoice_number"]
            or (out["notes"][:60] if out["notes"] else "")
        )

    record.canonical_fields = dict(out)
    return out


class RecordNormalizer:
    """Stage D normalizer that formats existing fields cleanly without fabricating missing values."""

    def normalize_one(self, record: ExtractedRecord) -> Dict[str, str]:
        """Normalize a single ExtractedRecord."""
        return normalize_record_fields(record)

    def normalize_all(
        self,
        records: List[ExtractedRecord],
        cancel_callback: Optional[Callable[[], bool]] = None,
    ) -> List[Dict[str, str]]:
        """Normalize all ExtractedRecord items in order."""
        normalized_rows: List[Dict[str, str]] = []
        for rec in records or []:
            if cancel_callback and cancel_callback():
                break
            normalized_rows.append(self.normalize_one(rec))
        return normalized_rows 
