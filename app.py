"""
app.py
------
Flask web application integrating:
- "Auto-Detect (Smart)" as the default analysis mode
- analyzer_mixer.py for data normalization, entity extraction, and blueprint generation
- document_renderer.py for styled .pdf, .docx, .md, and .txt outputs
- Persistent disk-backed batch metadata and artifact registry across Render restarts
- Download routes and UI controls for Clean PDF (.pdf), Clean Word (.docx),
  Clean Markdown (.md), Clean Plain Text (.txt), and Clean Excel (.xlsx).
"""
from __future__ import annotations

import csv
import io
import json
import math
import os
import re
import tempfile
import threading
import uuid
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl
from flask import (
    Flask,
    Response,
    abort,
    jsonify,
    render_template_string,
    request,
    send_file,
)
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import analyzer_mixer  # type: ignore
except ImportError:
    analyzer_mixer = None  # type: ignore

try:
    from document_renderer import RenderConfig, render_document  # type: ignore
except ImportError:
    RenderConfig = None  # type: ignore
    render_document = None  # type: ignore

APP_ROOT = Path(os.environ.get("BATCH_STORAGE_DIR", Path(__file__).resolve().parent / "batch_store"))
BATCHES_DIR = APP_ROOT / "batches"
UPLOADS_DIR = APP_ROOT / "uploads"
OUTPUTS_DIR = APP_ROOT / "outputs"
DEFAULT_MODE = "Auto-Detect (Smart)"
AVAILABLE_MODES: List[str] = [
    "Auto-Detect (Smart)",
    "Financial & Invoice Audit",
    "Sales & Ledger Reconciliation",
    "Inventory & Stock Operations",
    "Tabular & General Data",
]

_STATE_LOCK = threading.RLock()


def _ensure_storage_dirs() -> None:
    BATCHES_DIR.mkdir(parents=True, exist_ok=True)
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _safe_filename(name: str, fallback: str = "upload.csv") -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]", "_", os.path.basename(name or "")).strip("._")
    return cleaned or fallback


@dataclass
class BatchRecord:
    batch_id: str
    created_at: str
    updated_at: str
    mode: str = DEFAULT_MODE
    title: str = "Automated Analysis Report"
    status: str = "initialized"
    source_filename: str = ""
    columns: List[str] = field(default_factory=list)
    rows: List[Dict[str, Any]] = field(default_factory=list)
    blueprint: Dict[str, Any] = field(default_factory=dict)
    artifacts: Dict[str, str] = field(default_factory=dict)
    error: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, payload: Dict[str, Any]) -> "BatchRecord":
        return cls(
            batch_id=str(payload.get("batch_id") or uuid.uuid4().hex[:12]),
            created_at=str(payload.get("created_at") or _utc_now_iso()),
            updated_at=str(payload.get("updated_at") or _utc_now_iso()),
            mode=str(payload.get("mode") or DEFAULT_MODE),
            title=str(payload.get("title") or "Automated Analysis Report"),
            status=str(payload.get("status") or "initialized"),
            source_filename=str(payload.get("source_filename") or ""),
            columns=list(payload.get("columns") or []),
            rows=list(payload.get("rows") or []),
            blueprint=dict(payload.get("blueprint") or {}),
            artifacts=dict(payload.get("artifacts") or {}),
            error=payload.get("error"),
        )


def _batch_meta_path(batch_id: str) -> Path:
    clean_id = re.sub(r"[^A-Za-z0-9_-]", "", batch_id)
    return BATCHES_DIR / f"{clean_id}.json"


def save_batch_metadata(record: BatchRecord) -> Path:
    _ensure_storage_dirs()
    record.updated_at = _utc_now_iso()
    target = _batch_meta_path(record.batch_id)
    with _STATE_LOCK:
        fd, tmp_name = tempfile.mkstemp(dir=str(BATCHES_DIR), prefix=".batch_", suffix=".tmp")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(record.to_dict(), fh, indent=2, default=str)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp_name, target)
        except Exception:
            if os.path.exists(tmp_name):
                os.unlink(tmp_name)
            raise
    return target


def load_batch_metadata(batch_id: str) -> Optional[BatchRecord]:
    clean_id = re.sub(r"[^A-Za-z0-9_-]", "", batch_id or "")
    if not clean_id:
        return None
    path = _batch_meta_path(clean_id)
    with _STATE_LOCK:
        if not path.exists():
            return None
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            return BatchRecord.from_dict(data)
        except Exception:
            return None


def list_recent_batches(limit: int = 25) -> List[Dict[str, Any]]:
    _ensure_storage_dirs()
    with _STATE_LOCK:
        files = sorted(BATCHES_DIR.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    summaries: List[Dict[str, Any]] = []
    for p in files[:limit]:
        rec = load_batch_metadata(p.stem)
        if rec:
            summaries.append({
                "batch_id": rec.batch_id,
                "title": rec.title,
                "mode": rec.mode,
                "status": rec.status,
                "source_filename": rec.source_filename,
                "row_count": len(rec.rows),
                "col_count": len(rec.columns),
                "updated_at": rec.updated_at,
                "artifacts": sorted(rec.artifacts.keys()),
            })
    return summaries


def _parse_numeric_value(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(val) else None
    text = re.sub(r"[^0-9.-]", "", str(val).strip().replace(",", ""))
    if text in ("", "-", ".", "-."):
        return None
    try:
        num = float(text)
        return num if math.isfinite(num) else None
    except ValueError:
        return None


def _parse_tabular_bytes(raw_bytes: bytes, filename: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    ext = Path(filename or "").suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        ws = wb.active
        raw_rows = list(ws.iter_rows(values_only=True))
        if not raw_rows:
            return [], []
        headers = [
            str(h).strip() if h is not None and str(h).strip() else f"col_{i+1}"
            for i, h in enumerate(raw_rows[0])
        ]
        parsed: List[Dict[str, Any]] = []
        for r in raw_rows[1:]:
            if not any(v is not None and str(v).strip() != "" for v in r):
                continue
            parsed.append({
                headers[i]: ("" if i >= len(r) or r[i] is None else r[i])
                for i in range(len(headers))
            })
        return headers, parsed
    if ext == ".json":
        data = json.loads(raw_bytes.decode("utf-8", errors="replace"))
        if isinstance(data, dict):
            for key in ("rows", "data", "records", "items"):
                if isinstance(data.get(key), list):
                    data = data[key]
                    break
        if isinstance(data, list) and data and isinstance(data[0], dict):
            cols: List[str] = []
            for item in data:
                for k in item.keys():
                    if k not in cols:
                        cols.append(str(k))
            return cols, [{c: item.get(c, "") for c in cols} for item in data]
        return [], []
    text_content = raw_bytes.decode("utf-8-sig", errors="replace")
    sample = text_content[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    reader = csv.DictReader(io.StringIO(text_content), dialect=dialect)
    fieldnames = [str(f).strip() for f in (reader.fieldnames or []) if f is not None and str(f).strip()]
    rows_out: List[Dict[str, Any]] = []
    for row in reader:
        if not any(v is not None and str(v).strip() != "" for v in row.values()):
            continue
        rows_out.append({col: row.get(col, "") for col in fieldnames})
    return fieldnames, rows_out


def _fallback_profile_and_blueprint(
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    mode: str,
    raw_text: str = "",
) -> Dict[str, Any]:
    col_profile: Dict[str, Dict[str, Any]] = {}
    for col in columns:
        vals = [r.get(col) for r in rows]
        num_hits = sum(1 for v in vals if _parse_numeric_value(v) is not None)
        ratio = (num_hits / len(vals)) if vals else 0.0
        col_profile[col] = {
            "inferred_type": "numeric" if ratio >= 0.75 and vals else "text",
            "non_null_count": sum(1 for v in vals if v is not None and str(v).strip() != ""),
        }
    scenario_map = {
        "Auto-Detect (Smart)": ("auto_smart", "smart", 0.90, "#1E3A8A"),
        "Financial & Invoice Audit": ("invoice_audit", "financial", 0.88, "#0F766E"),
        "Sales & Ledger Reconciliation": ("ledger_reconciliation", "sales", 0.87, "#1D4ED8"),
        "Inventory & Stock Operations": ("inventory_operations", "inventory", 0.86, "#4338CA"),
        "Tabular & General Data": ("tabular_analysis", "general", 0.85, "#334155"),
    }
    scen, cat, conf, accent = scenario_map.get(mode, ("auto_smart", "smart", 0.88, "#1E3A8A"))
    combined_text = raw_text or " ".join(str(v) for r in rows[:25] for v in r.values())
    currencies = sorted(set(re.findall(r"\b(?:USD|EUR|GBP|JPY|CAD|AUD|CHF|TJS|RUB|CNY)\b", combined_text)))
    if not currencies and ("$" in combined_text):
        currencies = ["USD"]
    invoices = sorted(set(re.findall(r"\bINV[-_]?\d+\b", combined_text, re.IGNORECASE)))
    orders = sorted(set(re.findall(r"\bORD[-_]?\d+\b", combined_text, re.IGNORECASE)))
    return {
        "category": cat,
        "scenario": scen,
        "confidence": conf,
        "summary": f"Processed {len(rows)} records across {len(columns)} columns using {mode}.",
        "title_block": {
            "badge": mode.upper(),
            "subtitle": f"{cat.title()} • {len(rows)} rows • {len(columns)} columns",
        },
        "visual_decorations": {
            "accent_color": accent,
            "zebra_striping": True,
            "alert_badge": "",
        },
        "metadata": {
            "primary_currency": currencies[0] if currencies else None,
            "currencies": currencies,
            "invoice_numbers": invoices,
            "order_ids": orders,
            "anomalies": [],
        },
        "column_profile": col_profile,
    }


def run_analyzer_mixer(
    columns: List[str],
    rows: List[Dict[str, Any]],
    mode: str = DEFAULT_MODE,
    raw_text: str = "",
) -> Tuple[List[str], List[Dict[str, Any]], Dict[str, Any]]:
    clean_cols = list(columns)
    clean_rows = [dict(r) for r in rows]
    if analyzer_mixer is not None:
        for fn_name in ("analyze_and_build_blueprint", "run_mixer", "build_blueprint", "analyze_dataset"):
            fn = getattr(analyzer_mixer, fn_name, None)
            if callable(fn):
                try:
                    res = fn(clean_cols, clean_rows, mode=mode, raw_text=raw_text)
                    if isinstance(res, tuple) and len(res) == 3:
                        c_out, r_out, bp_out = res
                        return list(c_out or clean_cols), list(r_out or clean_rows), dict(bp_out or {})
                    if isinstance(res, dict):
                        c_out = list(res.get("columns") or clean_cols)
                        r_out = list(res.get("rows") or res.get("cleaned_rows") or clean_rows)
                        bp_out = dict(res.get("blueprint") or res)
                        return c_out, r_out, bp_out
                except TypeError:
                    try:
                        res = fn(clean_cols, clean_rows)
                        if isinstance(res, tuple) and len(res) == 3:
                            return list(res[0] or clean_cols), list(res[1] or clean_rows), dict(res[2] or {})
                        if isinstance(res, dict):
                            return (
                                list(res.get("columns") or clean_cols),
                                list(res.get("rows") or clean_rows),
                                dict(res.get("blueprint") or res),
                            )
                    except Exception:
                        pass
                except Exception:
                    pass
    bp = _fallback_profile_and_blueprint(clean_cols, clean_rows, mode=mode, raw_text=raw_text)
    return clean_cols, clean_rows, bp


def _generate_fallback_artifact(
    output_path: Path,
    fmt: str,
    title: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    summary = str(blueprint.get("summary") or "Analysis report.")
    if fmt == "md":
        lines = [f"# {title}", "", f"> {summary}", "", "## Records", ""]
        if columns:
            lines.append("| " + " | ".join(str(c) for c in columns) + " |")
            lines.append("| " + " | ".join("---" for _ in columns) + " |")
            for r in rows:
                lines.append("| " + " | ".join(str(r.get(c, "")) for c in columns) + " |")
        output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return output_path
    if fmt == "txt":
        lines = [title.upper(), "=" * 72, summary, "-" * 72]
        for idx, r in enumerate(rows, start=1):
            lines.append(f"Row {idx}: " + ", ".join(f"{k}={r.get(k, '')}" for k in columns))
        output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return output_path
    output_path.write_bytes(f"{title}\n{summary}\n".encode("utf-8"))
    return output_path


def generate_clean_xlsx(
    output_path: Path,
    title: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws_data = wb.active
    ws_data.title = "Clean Data"
    ws_sum = wb.create_sheet(title="Summary")

    accent_hex = str((blueprint.get("visual_decorations") or {}).get("accent_color") or "#1E3A8A").lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", accent_hex):
        accent_hex = "1E3A8A"

    hdr_fill = PatternFill(start_color=accent_hex, end_color=accent_hex, fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, bold=False, color="0F172A")
    total_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(
        left=thin_side,
        right=thin_side,
        top=Side(border_style="thin", color="0F172A"),
        bottom=Side(border_style="double", color="0F172A"),
    )

    ws_sum["A1"] = title
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color="0F172A")
    summary_entries = [
        ("Scenario", str(blueprint.get("scenario") or "auto_smart")),
        ("Category", str(blueprint.get("category") or "smart")),
        ("Confidence", f"{float(blueprint.get('confidence') or 0.9) * 100:.1f}%"),
        ("Row Count", len(rows)),
        ("Column Count", len(columns)),
        ("Executive Summary", str(blueprint.get("summary") or "")),
    ]
    for offset, (label, val) in enumerate(summary_entries, start=3):
        ws_sum.cell(row=offset, column=1, value=label).font = Font(name="Calibri", size=10, bold=True)
        ws_sum.cell(row=offset, column=2, value=val).font = body_font
    ws_sum.column_dimensions["A"].width = 22
    ws_sum.column_dimensions["B"].width = 72

    cols = list(columns) if columns else (list(rows[0].keys()) if rows else ["Value"])
    numeric_col_indices: List[int] = []
    for idx, col in enumerate(cols, start=1):
        c_cell = ws_data.cell(row=1, column=idx, value=str(col))
        c_cell.fill = hdr_fill
        c_cell.font = hdr_font
        c_cell.border = cell_border
        c_cell.alignment = Alignment(horizontal="center", vertical="center")
        vals = [_parse_numeric_value(r.get(col)) for r in rows]
        valid_nums = [v for v in vals if v is not None]
        norm_col = str(col).strip().lower()
        is_id = any(tok in norm_col for tok in ("id", "code", "sku", "year", "zip", "phone"))
        if not is_id and rows and (len(valid_nums) / len(rows)) >= 0.75:
            numeric_col_indices.append(idx)

    for r_idx, row_dict in enumerate(rows, start=2):
        for c_idx, col in enumerate(cols, start=1):
            raw_val = row_dict.get(col, "")
            num_val = _parse_numeric_value(raw_val) if c_idx in numeric_col_indices else None
            cell = ws_data.cell(row=r_idx, column=c_idx, value=num_val if num_val is not None else str(raw_val))
            cell.font = body_font
            cell.border = cell_border
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
            if num_val is not None:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.00"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    if rows and numeric_col_indices:
        tot_row_idx = len(rows) + 2
        for c_idx in range(1, len(cols) + 1):
            t_cell = ws_data.cell(row=tot_row_idx, column=c_idx)
            t_cell.fill = total_fill
            t_cell.font = total_font
            t_cell.border = total_border
            if c_idx in numeric_col_indices:
                col_letter = get_column_letter(c_idx)
                t_cell.value = f"=SUM({col_letter}2:{col_letter}{tot_row_idx - 1})"
                t_cell.alignment = Alignment(horizontal="right", vertical="center")
                t_cell.number_format = "#,##0.00"
            elif c_idx == 1:
                t_cell.value = "TOTAL"
                t_cell.alignment = Alignment(horizontal="left", vertical="center")

    for c_idx, col in enumerate(cols, start=1):
        col_letter = get_column_letter(c_idx)
        max_len = len(str(col))
        for r_idx in range(2, min(len(rows) + 2, 102)):
            v_str = str(ws_data.cell(row=r_idx, column=c_idx).value or "")
            max_len = max(max_len, len(v_str))
        ws_data.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)
    ws_data.freeze_panes = "A2"

    wb.save(output_path)
    return output_path


def _render_via_renderer(target_path: Path, fmt_key: str, record: BatchRecord, cfg: Any) -> Path:
    if render_document is not None:
        try:
            render_document(
                str(target_path),
                record.columns,
                record.rows,
                record.blueprint,
                fmt=fmt_key,
                config=cfg,
            )
            if target_path.exists() and target_path.stat().st_size > 0:
                return target_path
        except Exception:
            pass
    return _generate_fallback_artifact(target_path, fmt_key, record.title, record.columns, record.rows, record.blueprint)


def build_all_batch_artifacts(record: BatchRecord) -> BatchRecord:
    _ensure_storage_dirs()
    batch_out_dir = OUTPUTS_DIR / record.batch_id
    batch_out_dir.mkdir(parents=True, exist_ok=True)
    cfg = RenderConfig(title=record.title) if RenderConfig is not None else None

    specs: List[Tuple[str, str, Callable[[Path], Path]]] = [
        ("pdf", f"{record.batch_id}_clean.pdf", lambda p: _render_via_renderer(p, "pdf", record, cfg)),
        ("docx", f"{record.batch_id}_clean.docx", lambda p: _render_via_renderer(p, "docx", record, cfg)),
        ("md", f"{record.batch_id}_clean.md", lambda p: _render_via_renderer(p, "md", record, cfg)),
        ("txt", f"{record.batch_id}_clean.txt", lambda p: _render_via_renderer(p, "txt", record, cfg)),
        (
            "xlsx",
            f"{record.batch_id}_clean.xlsx",
            lambda p: generate_clean_xlsx(p, record.title, record.columns, record.rows, record.blueprint),
        ),
    ]

    artifacts: Dict[str, str] = dict(record.artifacts)
    for fmt_key, out_name, builder_fn in specs:
        target_path = batch_out_dir / out_name
        builder_fn(target_path)
        artifacts[fmt_key] = str(target_path)
    record.artifacts = artifacts
    record.status = "completed"
    save_batch_metadata(record)
    return record


def create_and_process_batch(
    columns: List[str],
    rows: List[Dict[str, Any]],
    mode: str = DEFAULT_MODE,
    title: str = "Automated Analysis Report",
    source_filename: str = "",
    raw_text: str = "",
) -> BatchRecord:
    _ensure_storage_dirs()
    batch_id = uuid.uuid4().hex[:12]
    now_ts = _utc_now_iso()
    selected_mode = mode if mode in AVAILABLE_MODES else DEFAULT_MODE
    record = BatchRecord(
        batch_id=batch_id,
        created_at=now_ts,
        updated_at=now_ts,
        mode=selected_mode,
        title=title.strip() or "Automated Analysis Report",
        status="processing",
        source_filename=_safe_filename(source_filename, "dataset.csv") if source_filename else "",
    )
    save_batch_metadata(record)
    try:
        clean_cols, clean_rows, bp = run_analyzer_mixer(columns, rows, mode=selected_mode, raw_text=raw_text)
        record.columns = clean_cols
        record.rows = clean_rows
        record.blueprint = bp
        save_batch_metadata(record)
        return build_all_batch_artifacts(record)
    except Exception as exc:
        record.status = "error"
        record.error = str(exc)
        save_batch_metadata(record)
        raise


INDEX_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Analyzer Mixer &amp; Document Renderer</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; margin: 0; background: #f8fafc; color: #0f172a; }
    .wrap { max-width: 1020px; margin: 28px auto; padding: 0 20px; }
    .card { background: #fff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 20px; margin-bottom: 18px; box-shadow: 0 1px 2px rgba(0,0,0,0.04); }
    h1 { margin: 0 0 6px; font-size: 22px; }
    .sub { color: #475569; margin: 0 0 16px; font-size: 14px; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; margin-bottom: 14px; }
    label { display: block; font-size: 12px; font-weight: 600; margin-bottom: 4px; color: #334155; }
    input[type="text"], select, textarea { width: 100%; box-sizing: border-box; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; }
    textarea { min-height: 110px; font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }
    .btn { display: inline-block; background: #1e3a8a; color: #fff; border: none; border-radius: 6px; padding: 9px 16px; font-size: 13px; font-weight: 600; cursor: pointer; text-decoration: none; }
    .btn:hover { background: #1e40af; }
    .dl-row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 12px; }
    .dl-btn { display: inline-block; background: #eff6ff; color: #1e3a8a; border: 1px solid #93c5fd; border-radius: 6px; padding: 7px 12px; font-size: 12px; font-weight: 600; text-decoration: none; }
    .dl-btn:hover { background: #dbeafe; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 12px; }
    th, td { border: 1px solid #e2e8f0; padding: 6px 8px; text-align: left; }
    th { background: #f1f5f9; font-weight: 700; }
    .badge { display: inline-block; background: #e0e7ff; color: #1e3a8a; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="card">
      <h1>Analyzer Mixer &amp; Multi-Format Renderer</h1>
      <p class="sub">Default mode: <strong>Auto-Detect (Smart)</strong> • Persistent batch storage across restarts</p>
      <form method="post" action="/process" enctype="multipart/form-data">
        <div class="grid">
          <div>
            <label for="mode">Analysis Mode</label>
            <select id="mode" name="mode">
              {% for m in modes %}
              <option value="{{ m }}" {% if m == selected_mode %}selected{% endif %}>{{ m }}</option>
              {% endfor %}
            </select>
          </div>
          <div>
            <label for="title">Report Title</label>
            <input id="title" name="title" type="text" value="{{ report_title }}" />
          </div>
          <div>
            <label for="file">Upload CSV / XLSX / JSON</label>
            <input id="file" name="file" type="file" accept=".csv,.xlsx,.xlsm,.json,.txt" />
          </div>
        </div>
        <div>
          <label for="csv_text">Or Paste CSV / Tabular Data</label>
          <textarea id="csv_text" name="csv_text" placeholder="invoice_number,vendor,amount\nINV-101,Acme Corp,1250.00">{{ sample_csv }}</textarea>
        </div>
        <div style="margin-top: 12px;">
          <button class="btn" type="submit">Run Smart Analysis &amp; Build Downloads</button>
        </div>
      </form>
    </div>
    {% if batch %}
    <div class="card">
      <span class="badge">{{ batch.mode }}</span>
      <h2 style="margin: 8px 0 4px;">{{ batch.title }} <small style="color:#64748b;font-weight:400;">({{ batch.batch_id }})</small></h2>
      <p class="sub">{{ batch.blueprint.get("summary", "") }}</p>
      <div class="dl-row">
        <a class="dl-btn" href="/download/{{ batch.batch_id }}/pdf">Clean PDF (.pdf)</a>
        <a class="dl-btn" href="/download/{{ batch.batch_id }}/docx">Clean Word (.docx)</a>
        <a class="dl-btn" href="/download/{{ batch.batch_id }}/md">Clean Markdown (.md)</a>
        <a class="dl-btn" href="/download/{{ batch.batch_id }}/txt">Clean Plain Text (.txt)</a>
        <a class="dl-btn" href="/download/{{ batch.batch_id }}/xlsx">Clean Excel (.xlsx)</a>
      </div>
      {% if batch.columns and batch.rows %}
      <table>
        <thead><tr>{% for col in batch.columns %}<th>{{ col }}</th>{% endfor %}</tr></thead>
        <tbody>
          {% for r in batch.rows[:25] %}
          <tr>{% for col in batch.columns %}<td>{{ r.get(col, "") }}</td>{% endfor %}</tr>
          {% endfor %}
        </tbody>
      </table>
      {% endif %}
    </div>
    {% endif %}
    {% if recent_batches %}
    <div class="card">
      <h3 style="margin-top:0;">Saved Batches on Disk</h3>
      <table>
        <thead><tr><th>Batch ID</th><th>Title</th><th>Mode</th><th>Rows</th><th>Updated</th><th>Downloads</th></tr></thead>
        <tbody>
          {% for b in recent_batches %}
          <tr>
            <td><a href="/batch/{{ b.batch_id }}">{{ b.batch_id }}</a></td>
            <td>{{ b.title }}</td>
            <td>{{ b.mode }}</td>
            <td>{{ b.row_count }}</td>
            <td>{{ b.updated_at }}</td>
            <td>
              <a href="/download/{{ b.batch_id }}/pdf">PDF</a> •
              <a href="/download/{{ b.batch_id }}/docx">DOCX</a> •
              <a href="/download/{{ b.batch_id }}/md">MD</a> •
              <a href="/download/{{ b.batch_id }}/txt">TXT</a> •
              <a href="/download/{{ b.batch_id }}/xlsx">XLSX</a>
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
    {% endif %}
  </div>
</body>
</html>"""


def create_app() -> Flask:
    _ensure_storage_dirs()
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024
    sample_csv = (
        "invoice_number,vendor,currency,amount\n"
        "INV-2026-01,Northwind Supply,USD,2450.00\n"
        "INV-2026-02,Contoso Logistics,USD,1180.50"
    )

    @app.get("/health")
    def health() -> Response:
        _ensure_storage_dirs()
        return jsonify({"status": "ok", "default_mode": DEFAULT_MODE, "storage_root": str(APP_ROOT)})

    @app.get("/")
    def index() -> str:
        recent = list_recent_batches(limit=15)
        latest_batch = load_batch_metadata(recent[0]["batch_id"]) if recent else None
        return render_template_string(
            INDEX_HTML,
            modes=AVAILABLE_MODES,
            selected_mode=DEFAULT_MODE,
            report_title="Smart Analysis Report",
            sample_csv=sample_csv,
            batch=latest_batch.to_dict() if latest_batch else None,
            recent_batches=recent,
        )

    @app.get("/batch/<batch_id>")
    def view_batch(batch_id: str) -> str:
        rec = load_batch_metadata(batch_id)
        if rec is None:
            abort(404)
        return render_template_string(
            INDEX_HTML,
            modes=AVAILABLE_MODES,
            selected_mode=rec.mode,
            report_title=rec.title,
            sample_csv="",
            batch=rec.to_dict(),
            recent_batches=list_recent_batches(limit=15),
        )

    @app.get("/api/batches/<batch_id>")
    def api_get_batch(batch_id: str) -> Response:
        rec = load_batch_metadata(batch_id)
        if rec is None:
            return jsonify({"error": "Batch not found"}), 404
        return jsonify(rec.to_dict())

    @app.post("/process")
    def process_upload() -> str:
        mode = request.form.get("mode") or DEFAULT_MODE
        title = request.form.get("title") or "Smart Analysis Report"
        pasted_text = request.form.get("csv_text") or ""
        uploaded = request.files.get("file")
        cols: List[str] = []
        rows: List[Dict[str, Any]] = []
        source_name = ""
        raw_text_buf = pasted_text

        if uploaded and uploaded.filename:
            source_name = _safe_filename(uploaded.filename)
            raw_bytes = uploaded.read()
            UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
            up_path = UPLOADS_DIR / f"{uuid.uuid4().hex[:8]}_{source_name}"
            up_path.write_bytes(raw_bytes)
            cols, rows = _parse_tabular_bytes(raw_bytes, source_name)
            raw_text_buf = raw_bytes.decode("utf-8", errors="ignore")
        elif pasted_text.strip():
            source_name = "pasted_input.csv"
            cols, rows = _parse_tabular_bytes(pasted_text.encode("utf-8"), source_name)

        if not cols and not rows:
            cols, rows = _parse_tabular_bytes(sample_csv.encode("utf-8"), "sample.csv")
            source_name = "sample.csv"

        rec = create_and_process_batch(
            columns=cols,
            rows=rows,
            mode=mode,
            title=title,
            source_filename=source_name,
            raw_text=raw_text_buf,
        )
        return render_template_string(
            INDEX_HTML,
            modes=AVAILABLE_MODES,
            selected_mode=rec.mode,
            report_title=rec.title,
            sample_csv=pasted_text,
            batch=rec.to_dict(),
            recent_batches=list_recent_batches(limit=15),
        )

    @app.get("/download/<batch_id>/<fmt>")
    def download_artifact(batch_id: str, fmt: str) -> Response:
        fmt_norm = (fmt or "").lower().strip()
        allowed = {"pdf", "docx", "md", "txt", "xlsx"}
        if fmt_norm not in allowed:
            abort(400)
        rec = load_batch_metadata(batch_id)
        if rec is None:
            abort(404)
        art_str = rec.artifacts.get(fmt_norm)
        art_path = Path(art_str) if art_str else (OUTPUTS_DIR / rec.batch_id / f"{rec.batch_id}_clean.{fmt_norm}")
        if not art_path.exists():
            rec = build_all_batch_artifacts(rec)
            art_path = Path(rec.artifacts[fmt_norm])
        mime_map = {
            "pdf": "application/pdf",
            "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "md": "text/markdown; charset=utf-8",
            "txt": "text/plain; charset=utf-8",
            "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }
        download_name = f"{Path(rec.source_filename or rec.batch_id).stem}_clean.{fmt_norm}"
        return send_file(
            str(art_path),
            mimetype=mime_map[fmt_norm],
            as_attachment=True,
            download_name=download_name,
        )

    return app


app = create_app()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=False)
