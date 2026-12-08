"""
file_loader.py - Part 1 of 2
Smart File & Document Cleaner (Safe File & Text Loader — Stage B)

Covers:
- Checking file type (.csv, .xlsx, .pdf, .txt), existence, and file size limits
- Reading CSV and XLSX sheets safely with encoding & sheet fallbacks
- Isolating empty, corrupted, or unreadable files into clear plain-English problems
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd

from config import DEFAULT_SETTINGS, ENCODING_FALLBACKS, SUPPORTED_EXTENSIONS
from models import InputSourceItem
from security_sanitizer import scrub_text


@dataclass
class LoadedSourcePayload:
    """Represents raw content loaded from a single InputSourceItem."""

    source_id: str
    source_name: str
    source_kind: str  # "csv_rows" | "xlsx_rows" | "text_block" | "pasted_text"
    rows: List[Dict[str, Any]] = field(default_factory=list)
    raw_text: str = ""
    warnings: List[str] = field(default_factory=list)
    error_reason: str = ""

    @property
    def is_valid(self) -> bool:
        return not bool(self.error_reason) and (bool(self.rows) or bool(self.raw_text.strip()))


def decode_text_bytes(raw_bytes: bytes) -> Tuple[str, Optional[str]]:
    """Decode raw bytes using ordered encoding fallbacks."""
    if not raw_bytes:
        return "", "File is empty (0 bytes) and has no text to read."

    for encoding in ENCODING_FALLBACKS:
        try:
            decoded = raw_bytes.decode(encoding)
            return decoded, None
        except UnicodeDecodeError:
            continue

    # Last-resort replacement decode so we still preserve readable characters if needed
    try:
        fallback_text = raw_bytes.decode("utf-8", errors="replace")
        if fallback_text.strip():
            return fallback_text, None
    except Exception:
        pass

    return "", "Could not read the text encoding in this file."


def _retry_call(func: Callable[[], Any], retries: int = 2, delay_sec: float = 0.25) -> Any:
    """Retry a transient read operation a small number of times before surfacing error."""
    last_exc: Optional[Exception] = None
    attempts = max(1, int(retries) + 1)
    for attempt in range(attempts):
        try:
            return func()
        except Exception as exc:
            last_exc = exc
            if attempt < attempts - 1:
                time.sleep(max(0.05, float(delay_sec)))
    if last_exc is not None:
        raise last_exc
    raise RuntimeError("Unexpected file read failure.")


def _validate_file_item(item: InputSourceItem) -> Tuple[Optional[Path], str]:
    """Check extension, path existence, and size limit before reading."""
    ext = (item.extension or Path(item.source_name).suffix).lower()
    if ext not in SUPPORTED_EXTENSIONS:
        allowed_str = ", ".join(SUPPORTED_EXTENSIONS)
        return None, f"Unsupported file type ('{ext or 'none'}'). Please use {allowed_str}."

    if not item.is_readable or not item.saved_copy_path:
        return None, item.error_reason or "Could not prepare a safe working copy of this file."

    path = Path(item.saved_copy_path)
    if not path.exists() or not path.is_file():
        return None, "Saved working copy of the file was not found."

    try:
        size_bytes = path.stat().st_size
    except OSError as exc:
        return None, f"Could not check file size ({scrub_text(exc)})."

    if size_bytes == 0:
        return None, "File is empty (0 bytes) and contains no information to check."

    max_bytes = int(DEFAULT_SETTINGS.max_file_size_mb) * 1024 * 1024
    if size_bytes > max_bytes:
        return (
            None,
            f"File is larger than the {DEFAULT_SETTINGS.max_file_size_mb} MB limit ({round(size_bytes / (1024 * 1024), 1)} MB).",
        )

    return path, ""


def _read_csv_file(path: Path, item: InputSourceItem) -> LoadedSourcePayload:
    """Read a .csv file safely across common encodings and delimiters."""
    raw_bytes = _retry_call(
        lambda: path.read_bytes(),
        retries=DEFAULT_SETTINGS.extraction_retries,
        delay_sec=DEFAULT_SETTINGS.extraction_retry_delay_sec,
    )
    decoded_text, decode_err = decode_text_bytes(raw_bytes)
    if decode_err or not decoded_text.strip():
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="csv_rows",
            error_reason=decode_err or "CSV file has no readable text.",
        )

    df: Optional[pd.DataFrame] = None
    last_err: str = ""
    for enc in ENCODING_FALLBACKS:
        try:
            df = pd.read_csv(
                path,
                encoding=enc,
                sep=None,
                engine="python",
                dtype=str,
                keep_default_na=False,
            )
            break
        except UnicodeDecodeError:
            continue
        except pd.errors.EmptyDataError:
            return LoadedSourcePayload(
                source_id=item.source_id,
                source_name=item.source_name,
                source_kind="csv_rows",
                error_reason="CSV file is empty or has no column headers.",
            )
        except Exception as exc:
            last_err = scrub_text(exc)

    if df is None:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="csv_rows",
            error_reason=f"Could not read CSV table ({last_err or 'invalid formatting'}).",
        )

    if df.empty:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="csv_rows",
            error_reason="CSV file has headers but 0 data rows to check.",
        )

    warnings: List[str] = []
    max_rows = int(DEFAULT_SETTINGS.max_rows_per_file)
    if len(df) > max_rows:
        warnings.append(
            f"Trimmed CSV rows from {len(df)} to the first {max_rows} rows to keep processing responsive."
        )
        df = df.iloc[:max_rows]

    rows: List[Dict[str, Any]] = []
    for idx, series in df.iterrows():
        row_dict: Dict[str, Any] = {}
        for col_name, val in series.items():
            clean_col = scrub_text(str(col_name)).strip()
            clean_val = scrub_text("" if val is None else str(val)).strip()
            row_dict[clean_col] = clean_val
        if any(v != "" for v in row_dict.values()):
            row_dict["__source_row__"] = f"row_{int(idx) + 2}"
            rows.append(row_dict)

    if not rows:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="csv_rows",
            error_reason="CSV file contains only blank cells and no usable rows.",
        )

    return LoadedSourcePayload(
        source_id=item.source_id,
        source_name=item.source_name,
        source_kind="csv_rows",
        rows=rows,
        warnings=warnings,
    )


def _read_xlsx_file(path: Path, item: InputSourceItem) -> LoadedSourcePayload:
    """Read all non-empty sheets of an .xlsx workbook safely."""
    try:
        excel_book = _retry_call(
            lambda: pd.ExcelFile(path, engine="openpyxl"),
            retries=DEFAULT_SETTINGS.extraction_retries,
            delay_sec=DEFAULT_SETTINGS.extraction_retry_delay_sec,
        )
    except Exception as exc:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="xlsx_rows",
            error_reason=f"Could not open Excel workbook ({scrub_text(exc)}).",
        )

    sheet_names = list(getattr(excel_book, "sheet_names", []) or [])
    if not sheet_names:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="xlsx_rows",
            error_reason="Excel file contains no sheets.",
        )

    rows: List[Dict[str, Any]] = []
    warnings: List[str] = []
    max_rows = int(DEFAULT_SETTINGS.max_rows_per_file)

    for sheet in sheet_names:
        try:
            df = pd.read_excel(
                excel_book,
                sheet_name=sheet,
                dtype=str,
                keep_default_na=False,
            )
        except Exception as exc:
            warnings.append(f"Skipped sheet '{scrub_text(sheet)}' ({scrub_text(exc)}).")
            continue

        if df is None or df.empty:
            continue

        for idx, series in df.iterrows():
            if len(rows) >= max_rows:
                warnings.append(
                    f"Reached the {max_rows}-row limit per file; remaining rows were held back."
                )
                break
            row_dict: Dict[str, Any] = {}
            for col_name, val in series.items():
                clean_col = scrub_text(str(col_name)).strip()
                clean_val = scrub_text("" if val is None else str(val)).strip()
                row_dict[clean_col] = clean_val
            if any(v != "" for v in row_dict.values()):
                row_dict["__source_sheet__"] = scrub_text(sheet)
                row_dict["__source_row__"] = f"{scrub_text(sheet)}:row_{int(idx) + 2}"
                rows.append(row_dict)

        if len(rows) >= max_rows:
            break

    try:
        excel_book.close()
    except Exception:
        pass

    if not rows:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="xlsx_rows",
            error_reason="Excel workbook has no data rows with content.",
        )

    return LoadedSourcePayload(
        source_id=item.source_id,
        source_name=item.source_name,
        source_kind="xlsx_rows",
        rows=rows,
        warnings=warnings,
    )
 

# ---------------------------------------------------------------------------
# TXT, PDF & Pasted Text Readers + Stage B Orchestrator
# ---------------------------------------------------------------------------

def _read_txt_file(path: Path, item: InputSourceItem) -> LoadedSourcePayload:
    """Read a .txt file safely and return its text block."""
    raw_bytes = _retry_call(
        lambda: path.read_bytes(),
        retries=DEFAULT_SETTINGS.extraction_retries,
        delay_sec=DEFAULT_SETTINGS.extraction_retry_delay_sec,
    )
    text, decode_err = decode_text_bytes(raw_bytes)
    if decode_err or not text.strip():
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="text_block",
            error_reason=decode_err or "Text file is empty or contains only blank lines.",
        )

    max_chars = int(DEFAULT_SETTINGS.max_pasted_chars)
    warnings: List[str] = []
    if len(text) > max_chars:
        warnings.append(
            f"Trimmed text file from {len(text)} to {max_chars} characters for fast checking."
        )
        text = text[:max_chars]

    return LoadedSourcePayload(
        source_id=item.source_id,
        source_name=item.source_name,
        source_kind="text_block",
        raw_text=text,
        warnings=warnings,
    )


def _read_pdf_file(path: Path, item: InputSourceItem) -> LoadedSourcePayload:
    """Extract text from a .pdf file safely; flag locked or scanned/image-only PDFs."""
    text_pages: List[str] = []
    pypdf_used = False

    try:
        from pypdf import PdfReader  # type: ignore

        pypdf_used = True
        reader = _retry_call(
            lambda: PdfReader(str(path)),
            retries=DEFAULT_SETTINGS.extraction_retries,
            delay_sec=DEFAULT_SETTINGS.extraction_retry_delay_sec,
        )
        if getattr(reader, "is_encrypted", False):
            unlocked = False
            try:
                res = reader.decrypt("")
                unlocked = bool(res)
            except Exception:
                unlocked = False
            if not unlocked:
                return LoadedSourcePayload(
                    source_id=item.source_id,
                    source_name=item.source_name,
                    source_kind="text_block",
                    error_reason="Could not read PDF because it is password-locked.",
                )

        for idx, page in enumerate(reader.pages, start=1):
            try:
                page_txt = page.extract_text() or ""
            except Exception:
                page_txt = ""
            if page_txt.strip():
                text_pages.append(f"[Page {idx}]\n{page_txt.strip()}")

    except ImportError:
        pypdf_used = False
    except Exception as exc:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="text_block",
            error_reason=f"Could not open PDF file cleanly ({scrub_text(exc)}).",
        )

    if not text_pages:
        try:
            import pdfplumber  # type: ignore

            with pdfplumber.open(str(path)) as pdf:
                for idx, page in enumerate(pdf.pages, start=1):
                    try:
                        page_txt = page.extract_text() or ""
                    except Exception:
                        page_txt = ""
                    if page_txt.strip():
                        text_pages.append(f"[Page {idx}]\n{page_txt.strip()}")
        except ImportError:
            if not pypdf_used:
                return LoadedSourcePayload(
                    source_id=item.source_id,
                    source_name=item.source_name,
                    source_kind="text_block",
                    error_reason="PDF reader library is not installed on this server.",
                )
        except Exception as exc:
            return LoadedSourcePayload(
                source_id=item.source_id,
                source_name=item.source_name,
                source_kind="text_block",
                error_reason=f"Could not read PDF pages ({scrub_text(exc)}).",
            )

    joined_text = "\n\n".join(text_pages).strip()
    if not joined_text:
        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="text_block",
            error_reason="Could not read clear text from this PDF (it may be scanned or blank).",
        )

    max_chars = int(DEFAULT_SETTINGS.max_pasted_chars)
    warnings: List[str] = []
    if len(joined_text) > max_chars:
        warnings.append(
            f"Trimmed extracted PDF text from {len(joined_text)} to {max_chars} characters."
        )
        joined_text = joined_text[:max_chars]

    return LoadedSourcePayload(
        source_id=item.source_id,
        source_name=item.source_name,
        source_kind="text_block",
        raw_text=joined_text,
        warnings=warnings,
    )


class FileLoader:
    """Stage B loader that reads files and pasted text without crashing on bad inputs."""

    def load_source(self, item: InputSourceItem) -> LoadedSourcePayload:
        """Load a single InputSourceItem into a LoadedSourcePayload."""
        if item.source_kind == "pasted_text":
            raw_text = ""
            if item.saved_copy_path and Path(item.saved_copy_path).is_file():
                try:
                    raw_text = Path(item.saved_copy_path).read_text(encoding="utf-8", errors="replace")
                except Exception as exc:
                    return LoadedSourcePayload(
                        source_id=item.source_id,
                        source_name=item.source_name,
                        source_kind="pasted_text",
                        error_reason=f"Could not read pasted text ({scrub_text(exc)}).",
                    )
            if not raw_text.strip():
                return LoadedSourcePayload(
                    source_id=item.source_id,
                    source_name=item.source_name,
                    source_kind="pasted_text",
                    error_reason="Pasted text is empty.",
                )

            max_chars = int(DEFAULT_SETTINGS.max_pasted_chars)
            warnings: List[str] = []
            if len(raw_text) > max_chars:
                warnings.append(
                    f"Trimmed pasted text from {len(raw_text)} to {max_chars} characters."
                )
                raw_text = raw_text[:max_chars]

            return LoadedSourcePayload(
                source_id=item.source_id,
                source_name=item.source_name,
                source_kind="pasted_text",
                raw_text=raw_text,
                warnings=warnings,
            )

        valid_path, err = _validate_file_item(item)
        if err or valid_path is None:
            return LoadedSourcePayload(
                source_id=item.source_id,
                source_name=item.source_name,
                source_kind="text_block",
                error_reason=err or "File could not be validated.",
            )

        ext = valid_path.suffix.lower()
        if ext == ".csv":
            return _read_csv_file(valid_path, item)
        if ext == ".xlsx":
            return _read_xlsx_file(valid_path, item)
        if ext == ".txt":
            return _read_txt_file(valid_path, item)
        if ext == ".pdf":
            return _read_pdf_file(valid_path, item)

        return LoadedSourcePayload(
            source_id=item.source_id,
            source_name=item.source_name,
            source_kind="text_block",
            error_reason=f"Unsupported file type ('{ext}').",
        )

    def load_all(
        self,
        sources: List[InputSourceItem],
        cancel_callback: Optional[Callable[[], bool]] = None,
    ) -> Tuple[List[LoadedSourcePayload], List[LoadedSourcePayload]]:
        """Load all sources, returning (valid_payloads, failed_payloads)."""
        valid_payloads: List[LoadedSourcePayload] = []
        failed_payloads: List[LoadedSourcePayload] = []

        for item in sources or []:
            if cancel_callback and cancel_callback():
                break
            payload = self.load_source(item)
            if payload.is_valid:
                valid_payloads.append(payload)
            else:
                failed_payloads.append(payload)

        return valid_payloads, failed_payloads 
