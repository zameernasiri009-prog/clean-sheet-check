"""
security_sanitizer.py - Part 1 of 2
Smart File & Document Cleaner (Safety, Redaction & Path Containment Guards)

Covers:
- Stripping passwords, API keys, bearer tokens, secrets, and OTP/pin codes
- Safe filename sanitization (blocks directory traversal & weird control chars)
- Path containment checks inside approved batch/output directories
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# ---------------------------------------------------------------------------
# 1. Secret & Sensitive Credential Patterns (Stage J Guardrail)
# ---------------------------------------------------------------------------

KEY_VALUE_SECRET_PATTERN: re.Pattern[str] = re.compile(
    r"(?i)\b(api[_-]?key|secret[_-]?key|client[_-]?secret|access[_-]?token|"
    r"refresh[_-]?token|auth[_-]?token|bearer|password|passwd|pwd|private[_-]?key)\b"
    r"\s*[:=]\s*['\"]?([^\s,'\";)}\]]{4,})['\"]?"
)

BEARER_HEADER_PATTERN: re.Pattern[str] = re.compile(
    r"(?i)\bBearer\s+[A-Za-z0-9\-._~+/]+=*"
)

KNOWN_TOKEN_PREFIXES_PATTERN: re.Pattern[str] = re.compile(
    r"\b(sk-[A-Za-z0-9]{12,}|ghp_[A-Za-z0-9]{16,}|gho_[A-Za-z0-9]{16,}|"
    r"glpat-[A-Za-z0-9\-_]{16,}|xox[baprs]-[A-Za-z0-9\-]{10,}|"
    r"AIza[0-9A-Za-z\-_]{16,}|AKIA[0-9A-Z]{12,})\b"
)

JWT_LIKE_PATTERN: re.Pattern[str] = re.compile(
    r"\beyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\b"
)

OTP_CODE_PATTERN: re.Pattern[str] = re.compile(
    r"(?i)\b(?:otp|login\s*code|verification\s*code|pin)\s*(?:is|:|=|-)?\s*(\d{4,8})\b"
)

CONTROL_CHARS_PATTERN: re.Pattern[str] = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def scrub_text(value: Any) -> str:
    """Redact credentials, tokens, secrets, and control characters from text."""
    if value is None:
        return ""
    text = str(value)
    text = CONTROL_CHARS_PATTERN.sub(" ", text)

    def _replace_kv(match: re.Match[str]) -> str:
        key_part = match.group(1)
        return f"{key_part}=[REDACTED]"

    text = KEY_VALUE_SECRET_PATTERN.sub(_replace_kv, text)
    text = BEARER_HEADER_PATTERN.sub("Bearer [REDACTED]", text)
    text = KNOWN_TOKEN_PREFIXES_PATTERN.sub("[REDACTED_KEY]", text)
    text = JWT_LIKE_PATTERN.sub("[REDACTED_TOKEN]", text)
    text = OTP_CODE_PATTERN.sub(
        lambda m: m.group(0).replace(m.group(1), "[REDACTED]"),
        text,
    )
    return text


def scrub_record(record: Dict[str, Any]) -> Dict[str, Any]:
    """Return a copy of a dictionary with all keys and values scrubbed."""
    sanitized: Dict[str, Any] = {}
    for raw_key, raw_val in (record or {}).items():
        clean_key = scrub_text(raw_key)
        if isinstance(raw_val, dict):
            sanitized[clean_key] = scrub_record(raw_val)
        elif isinstance(raw_val, list):
            sanitized[clean_key] = [
                scrub_record(item) if isinstance(item, dict) else scrub_text(item)
                for item in raw_val
            ]
        elif isinstance(raw_val, tuple):
            sanitized[clean_key] = tuple(
                scrub_record(item) if isinstance(item, dict) else scrub_text(item)
                for item in raw_val
            )
        elif isinstance(raw_val, str):
            sanitized[clean_key] = scrub_text(raw_val)
        else:
            sanitized[clean_key] = raw_val
    return sanitized


def scrub_records_list(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Sanitize a list of row dictionaries cleanly."""
    return [scrub_record(row) for row in (rows or [])]


# ---------------------------------------------------------------------------
# 2. Safe Filenames & Path Containment Helpers
# ---------------------------------------------------------------------------

def sanitize_filename(filename: Optional[str], fallback: str = "uploaded_file") -> str:
    """Turn any user-supplied filename into a safe, traversal-free name."""
    raw = "" if filename is None else str(filename)
    raw = CONTROL_CHARS_PATTERN.sub("", raw).strip()
    base = os.path.basename(raw)
    base = base.replace("\\", "_").replace("/", "_").replace("..", "_")
    cleaned = re.sub(r"[^A-Za-z0-9._-]", "_", base)
    cleaned = re.sub(r"_+", "_", cleaned).strip("._")
    if not cleaned:
        cleaned = fallback
    return cleaned[:120]


def is_path_within_root(target_path: Path, allowed_root: Path) -> bool:
    """Verify target_path resolves strictly inside allowed_root (no escape)."""
    try:
        resolved_target = target_path.resolve()
        resolved_root = allowed_root.resolve()
        return resolved_target == resolved_root or resolved_root in resolved_target.parents
    except OSError:
        return False
      

# ---------------------------------------------------------------------------
# 3. Batch ID Validation & Final Safety Audit Helpers (Stage J)
# ---------------------------------------------------------------------------

BATCH_ID_PATTERN: re.Pattern[str] = re.compile(r"^batch_[0-9]{8}_[0-9]{6}(?:_[0-9]{1,6})?$")


def is_valid_batch_id(batch_id: Optional[str]) -> bool:
    """Check that a batch ID matches the expected batch_YYYYMMDD_HHMMSS format."""
    if not batch_id or not isinstance(batch_id, str):
        return False
    return bool(BATCH_ID_PATTERN.match(batch_id.strip()))


def safe_resolve_output_path(outputs_dir: Path, filename: str) -> Tuple[Optional[Path], str]:
    """Resolve an output file path strictly inside outputs_dir."""
    safe_name = sanitize_filename(filename, fallback="output_file.txt")
    candidate = outputs_dir / safe_name
    if not is_path_within_root(candidate, outputs_dir):
        return None, "Blocked unsafe output path outside the batch folder."
    return candidate, ""


def audit_and_scrub_outputs(
    clean_rows: List[Dict[str, Any]],
    problem_rows: List[Dict[str, Any]],
    routing_notes: List[str],
    activity_log: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[str], List[Dict[str, Any]], int]:
    """Run final Stage J safety scrubbing across rows, notes, and activity logs."""
    redactions_applied = 0

    def _scrub_with_count(text: str) -> str:
        nonlocal redactions_applied
        scrubbed = scrub_text(text)
        if scrubbed != text:
            redactions_applied += 1
        return scrubbed

    safe_clean: List[Dict[str, Any]] = []
    for row in clean_rows or []:
        new_row: Dict[str, Any] = {}
        for k, v in row.items():
            sk = _scrub_with_count(str(k))
            sv = _scrub_with_count(v) if isinstance(v, str) else v
            new_row[sk] = sv
        safe_clean.append(new_row)

    safe_problem: List[Dict[str, Any]] = []
    for row in problem_rows or []:
        new_row = {}
        for k, v in row.items():
            sk = _scrub_with_count(str(k))
            sv = _scrub_with_count(v) if isinstance(v, str) else v
            new_row[sk] = sv
        safe_problem.append(new_row)

    safe_notes = [_scrub_with_count(n) for n in (routing_notes or [])]

    safe_logs: List[Dict[str, Any]] = []
    for entry in activity_log or []:
        cleaned_entry = scrub_record(entry)
        if cleaned_entry != entry:
            redactions_applied += 1
        safe_logs.append(cleaned_entry)

    return safe_clean, safe_problem, safe_notes, safe_logs, redactions_applied
