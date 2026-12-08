"""
extractor.py - Part 1 of 2
Smart File & Document Cleaner (Structured & Text Field Extractor — Stage C)

Covers:
- Header normalization & alias mapping for CSV/XLSX rows
- Pattern extraction for emails, phone numbers, order IDs, invoice numbers,
  amounts, currencies, dates, and names from text/PDF/pasted lines
- Preserving source file & source row provenance on every record
"""

from __future__ import annotations

import re
from typing import Any, Callable, Dict, List, Optional

from config import COLUMN_ALIASES, OUTPUT_COLUMNS
from file_loader import LoadedSourcePayload
from models import ExtractedRecord
from security_sanitizer import scrub_text


# ---------------------------------------------------------------------------
# 1. Regex Patterns for Unstructured Text & Document Lines
# ---------------------------------------------------------------------------

EMAIL_REGEX: re.Pattern[str] = re.compile(
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
)

PHONE_REGEX: re.Pattern[str] = re.compile(
    r"(?<!\w)(\+?\d[\d\s\-().]{6,18}\d)(?!\w)"
)

ORDER_ID_REGEX: re.Pattern[str] = re.compile(
    r"(?i)\b(?:order(?:\s*(?:id|no|num|number|#))?)\s*[:#-]?\s*([A-Z]{1,6}[-_]?\d{2,10}|\d{3,10})\b"
)

INVOICE_NO_REGEX: re.Pattern[str] = re.compile(
    r"(?i)\b(?:inv(?:oice)?(?:\s*(?:no|num|number|id|#))?|bill\s*(?:no|#)?)[:#-]?\s*([A-Z0-9_-]{2,16})\b"
)

AMOUNT_WITH_CURRENCY_REGEX: re.Pattern[str] = re.compile(
    r"(?i)(?:(?P<sym>[$€£¥]|somoni|tjs|usd|eur|rub)\s*(?P<num1>-?\d[\d,\s]*(?:[.,]\d{1,2})?))|"
    r"(?:(?P<num2>-?\d[\d,\s]*(?:[.,]\d{1,2})?)\s*(?P<unit>[$€£¥]|somoni|tjs|usd|eur|rub))"
)

DATE_REGEX: re.Pattern[str] = re.compile(
    r"\b(?:\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|"
    r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4})\b",
    re.IGNORECASE,
)


def normalize_header_key(raw_key: Any, index: int = 0) -> str:
    """Convert a raw column header into a lowercase snake_case lookup key."""
    text = "" if raw_key is None else str(raw_key)
    text = re.sub(r"\s+", "_", text.strip().lower())
    text = re.sub(r"[^a-z0-9_]", "", text)
    return text or f"col_{index + 1}"


def _empty_canonical_dict(source_file: str, source_row: str) -> Dict[str, str]:
    """Build a canonical record dict initialized with empty strings."""
    base: Dict[str, str] = {col: "" for col in OUTPUT_COLUMNS}
    base["source_file"] = scrub_text(source_file)
    base["source_row"] = scrub_text(source_row)
    return base

# ---------------------------------------------------------------------------
# 2. Row Extraction & Text Line Extraction Helpers
# ---------------------------------------------------------------------------

def _extract_from_tabular_row(
    raw_row: Dict[str, Any],
    source_name: str,
    record_id: str,
) -> ExtractedRecord:
    """Map a dictionary row from CSV/XLSX into canonical columns without inventing values."""
    source_row = str(raw_row.get("__source_row__", "row_unknown")).strip() or "row_unknown"
    canonical = _empty_canonical_dict(source_file=source_name, source_row=source_row)

    cleaned_raw: Dict[str, Any] = {}
    keyed_lookup: Dict[str, str] = {}

    for idx, (k, v) in enumerate(raw_row.items()):
        if str(k).startswith("__"):
            continue
        clean_k = scrub_text(str(k)).strip()
        clean_v = scrub_text("" if v is None else str(v)).strip()
        cleaned_raw[clean_k] = clean_v
        norm_k = normalize_header_key(clean_k, idx)
        if clean_v and clean_v.lower() not in ("nan", "none", "null"):
            keyed_lookup[norm_k] = clean_v

    for canonical_col, aliases in COLUMN_ALIASES.items():
        if canonical_col in ("source_file", "source_row"):
            continue
        for alias in aliases:
            alias_norm = normalize_header_key(alias, 0)
            if alias_norm in keyed_lookup and keyed_lookup[alias_norm]:
                canonical[canonical_col] = keyed_lookup[alias_norm]
                break

    if not canonical["contact_value"]:
        canonical["contact_value"] = canonical["phone"] or canonical["email"]

    if not canonical["record_title"]:
        canonical["record_title"] = (
            canonical["full_name"]
            or canonical["order_id"]
            or canonical["invoice_number"]
            or canonical["notes"][:60]
            or source_row
        )

    return ExtractedRecord(
        record_id=record_id,
        source_file=scrub_text(source_name),
        source_row=source_row,
        raw_fields=cleaned_raw,
        canonical_fields=canonical,
    )


def _extract_from_text_line(
    line: str,
    source_name: str,
    line_number: int,
    record_id: str,
) -> ExtractedRecord:
    """Parse one non-empty line from TXT, PDF, or pasted text into structured fields."""
    clean_line = scrub_text(line).strip()
    source_row = f"line_{line_number}"
    canonical = _empty_canonical_dict(source_file=source_name, source_row=source_row)
    canonical["notes"] = clean_line

    email_match = EMAIL_REGEX.search(clean_line)
    if email_match:
        canonical["email"] = email_match.group(0).strip()

    # Avoid misreading long order/invoice numbers or dates as phone numbers
    for p_match in PHONE_REGEX.finditer(clean_line):
        candidate_phone = p_match.group(1).strip()
        digits_only = re.sub(r"\D", "", candidate_phone)
        if 7 <= len(digits_only) <= 15:
            # Skip if it looks like a plain YYYYMMDD date
            if not (len(digits_only) == 8 and digits_only.startswith(("19", "20"))):
                canonical["phone"] = candidate_phone
                break

    order_match = ORDER_ID_REGEX.search(clean_line)
    if order_match:
        canonical["order_id"] = order_match.group(1).strip()

    inv_match = INVOICE_NO_REGEX.search(clean_line)
    if inv_match:
        canonical["invoice_number"] = inv_match.group(1).strip()

    date_match = DATE_REGEX.search(clean_line)
    if date_match:
        canonical["date"] = date_match.group(0).strip()

    amt_match = AMOUNT_WITH_CURRENCY_REGEX.search(clean_line)
    if amt_match:
        num_val = (amt_match.group("num1") or amt_match.group("num2") or "").strip()
        curr_val = (amt_match.group("sym") or amt_match.group("unit") or "").strip()
        if num_val:
            canonical["amount"] = num_val
        if curr_val:
            canonical["currency"] = curr_val

    # Attempt to pick a name/title from the first delimited segment if it is not email/number/date
    segments = [seg.strip() for seg in re.split(r"\s*[|;,]\s*", clean_line) if seg.strip()]
    low_confidence = False
    notes_list: List[str] = []

    if segments:
        first_seg = segments[0]
        is_email_seg = bool(EMAIL_REGEX.fullmatch(first_seg))
        is_num_or_phone = bool(re.fullmatch(r"[+\d\s().$€£¥,/-]{3,}", first_seg))
        if not is_email_seg and not is_num_or_phone and len(first_seg) <= 80:
            canonical["full_name"] = first_seg
            canonical["record_title"] = first_seg

    if not canonical["contact_value"]:
        canonical["contact_value"] = canonical["phone"] or canonical["email"]

    if not canonical["record_title"]:
        canonical["record_title"] = (
            canonical["full_name"]
            or canonical["order_id"]
            or canonical["invoice_number"]
            or clean_line[:60]
        )
        low_confidence = True
        notes_list.append("Extracted from free text line; key fields may need checking.")

    return ExtractedRecord(
        record_id=record_id,
        source_file=scrub_text(source_name),
        source_row=source_row,
        raw_fields={"line_text": clean_line},
        canonical_fields=canonical,
        low_confidence=low_confidence,
        extraction_notes=notes_list,
    )


# ---------------------------------------------------------------------------
# 3. Stage C Orchestrator
# ---------------------------------------------------------------------------

class RecordExtractor:
    """Stage C extractor converting LoadedSourcePayload items into ExtractedRecord items."""

    def __init__(self) -> None:
        self._counter: int = 0

    def _next_id(self) -> str:
        self._counter += 1
        return f"rec_{self._counter:05d}"

    def extract_from_payload(
        self,
        payload: LoadedSourcePayload,
        cancel_callback: Optional[Callable[[], bool]] = None,
    ) -> List[ExtractedRecord]:
        """Extract candidate records from one valid LoadedSourcePayload."""
        results: List[ExtractedRecord] = []
        if not payload or not payload.is_valid:
            return results

        if payload.rows:
            for raw_row in payload.rows:
                if cancel_callback and cancel_callback():
                    break
                if not isinstance(raw_row, dict):
                    continue
                if not any(
                    str(v).strip()
                    for k, v in raw_row.items()
                    if not str(k).startswith("__")
                ):
                    continue
                results.append(
                    _extract_from_tabular_row(
                        raw_row=raw_row,
                        source_name=payload.source_name,
                        record_id=self._next_id(),
                    )
                )
            return results

        if payload.raw_text.strip():
            lines = payload.raw_text.splitlines()
            non_empty_idx = 0
            for raw_line in lines:
                if cancel_callback and cancel_callback():
                    break
                stripped = raw_line.strip()
                if not stripped or stripped.startswith("[Page "):
                    continue
                non_empty_idx += 1
                results.append(
                    _extract_from_text_line(
                        line=stripped,
                        source_name=payload.source_name,
                        line_number=non_empty_idx,
                        record_id=self._next_id(),
                    )
                )

        return results

    def extract_all(
        self,
        payloads: List[LoadedSourcePayload],
        cancel_callback: Optional[Callable[[], bool]] = None,
    ) -> List[ExtractedRecord]:
        """Extract records across all loaded payloads."""
        self._counter = 0
        all_records: List[ExtractedRecord] = []
        for payload in payloads or []:
            if cancel_callback and cancel_callback():
                break
            all_records.extend(self.extract_from_payload(payload, cancel_callback=cancel_callback))
        return all_records
  
