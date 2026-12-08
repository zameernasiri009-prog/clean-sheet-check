"""
analyzer_mixer.py
-----------------
The "Brain" (Mixer) module that inspects uploaded columns, rows, and raw text,
scores and matches the scenario + category, extracts order IDs, invoice numbers,
currencies, dates, and anomalies, and selects title block, visual decoration,
and placement rules.
"""
from __future__ import annotations
import math
import re
import statistics
from collections import Counter
from dataclasses import dataclass, field, asdict
from datetime import datetime
from enum import Enum
from typing import Any, Dict, List, Optional, Sequence, Tuple
class Category(str, Enum):
    FINANCIAL = "financial"
    COMMERCE = "commerce"
    OPERATIONS = "operations"
    ANALYTICS = "analytics"
    GENERAL = "general"
class Scenario(str, Enum):
    INVOICE_AUDIT = "invoice_audit"
    PO_RECON = "purchase_order_reconciliation"
    SALES_LEDGER = "sales_ledger"
    EXPENSE_REPORT = "expense_report"
    INVENTORY_STOCK = "inventory_stock"
    KPI_TELEMETRY = "kpi_telemetry"
    RAW_DOCUMENT = "raw_document"
class AnomalySeverity(str, Enum):
    LOW = "low"
    MEDIUM = "medium"
    HIGH = "high"
@dataclass
class Anomaly:
    code: str
    message: str
    severity: AnomalySeverity = AnomalySeverity.MEDIUM
    field_name: Optional[str] = None
    row_index: Optional[int] = None
    sample_value: Optional[Any] = None
@dataclass
class ExtractedMetadata:
    order_ids: List[str] = field(default_factory=list)
    invoice_numbers: List[str] = field(default_factory=list)
    currencies: List[str] = field(default_factory=list)
    primary_currency: Optional[str] = None
    dates: List[str] = field(default_factory=list)
    date_range: Tuple[Optional[str], Optional[str]] = (None, None)
    totals_detected: List[float] = field(default_factory=list)
    anomalies: List[Anomaly] = field(default_factory=list)
@dataclass
class ScenarioRule:
    scenario: Scenario
    category: Category
    column_keywords: Dict[str, float]
    text_keywords: Dict[str, float]
    required_entities: List[str] = field(default_factory=list)
    title_block: Dict[str, Any] = field(default_factory=dict)
    visual_decorations: Dict[str, Any] = field(default_factory=dict)
    placement_rules: Dict[str, Any] = field(default_factory=dict)
@dataclass
class MixerResult:
    category: Category
    scenario: Scenario
    confidence: float
    scores: Dict[str, float]
    metadata: ExtractedMetadata
    title_block: Dict[str, Any]
    visual_decorations: Dict[str, Any]
    placement_rules: Dict[str, Any]
    column_profile: Dict[str, Dict[str, Any]]
    row_count: int
    column_count: int
    summary: str
    def to_dict(self) -> Dict[str, Any]:
        data = asdict(self)
        data["category"] = self.category.value
        data["scenario"] = self.scenario.value
        for item in data["metadata"]["anomalies"]:
            if isinstance(item.get("severity"), AnomalySeverity):
                item["severity"] = item["severity"].value
        return data
SCENARIO_RULES: List[ScenarioRule] = [
    ScenarioRule(
        scenario=Scenario.INVOICE_AUDIT,
        category=Category.FINANCIAL,
        column_keywords={"invoice": 3.0, "inv_no": 3.5, "invoice_id": 3.5, "invoice_number": 3.5, "tax": 2.0, "vat": 2.2, "subtotal": 2.2, "total": 2.0, "due_date": 2.5, "vendor": 2.0, "supplier": 2.0, "amount_due": 2.5, "balance": 1.5},
        text_keywords={"invoice": 2.5, "bill to": 2.0, "tax invoice": 3.5, "vat": 1.8, "due date": 2.2, "remittance": 2.0, "amount due": 2.4, "payment terms": 1.8},
        required_entities=["invoice_number", "currency"],
        title_block={"style": "formal_ledger", "badge": "INVOICE AUDIT", "show_period": True, "show_currency_pill": True, "subtitle_template": "Financial Verification • {row_count} rows • {currency}"},
        visual_decorations={"accent_color": "#1E3A8A", "header_border": "solid_2px", "zebra_striping": True, "highlight_anomalies": True, "callout_icon": "shield-check"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "below_header", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 4},
    ),
    ScenarioRule(
        scenario=Scenario.PO_RECON,
        category=Category.COMMERCE,
        column_keywords={"po_number": 3.5, "po_no": 3.5, "purchase_order": 3.5, "order_id": 3.0, "order_no": 2.8, "sku": 2.2, "unit_price": 2.2, "qty": 1.8, "quantity": 1.8, "received_qty": 2.8, "ordered_qty": 2.8, "vendor": 1.8},
        text_keywords={"purchase order": 3.5, "po #": 3.0, "order id": 2.5, "ship to": 2.0, "fulfillment": 1.8, "backorder": 2.2, "line item": 1.6},
        required_entities=["order_id"],
        title_block={"style": "split_operational", "badge": "PO RECONCILIATION", "show_period": True, "show_currency_pill": True, "subtitle_template": "Order vs. Fulfillment • {row_count} items"},
        visual_decorations={"accent_color": "#0F766E", "header_border": "accent_bar", "zebra_striping": True, "highlight_anomalies": True, "callout_icon": "package-check"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "top_right", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 4},
    ),
    ScenarioRule(
        scenario=Scenario.SALES_LEDGER,
        category=Category.COMMERCE,
        column_keywords={"order_id": 3.0, "order_date": 2.5, "revenue": 2.8, "sales": 2.5, "customer": 2.0, "region": 1.5, "channel": 1.6, "discount": 1.8, "net_sales": 2.6, "gross_sales": 2.6, "profit": 2.0},
        text_keywords={"sales report": 2.8, "revenue": 2.0, "gross sales": 2.5, "net sales": 2.5, "order": 1.5, "customer": 1.5, "conversion": 1.8},
        required_entities=["currency"],
        title_block={"style": "executive_gradient", "badge": "SALES LEDGER", "show_period": True, "show_currency_pill": True, "subtitle_template": "Commercial Performance • {date_start} -> {date_end}"},
        visual_decorations={"accent_color": "#2563EB", "header_border": "bottom_accent", "zebra_striping": True, "highlight_anomalies": True, "callout_icon": "trending-up"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "inline_summary", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 5},
    ),
    ScenarioRule(
        scenario=Scenario.EXPENSE_REPORT,
        category=Category.FINANCIAL,
        column_keywords={"expense": 3.0, "expense_id": 3.2, "category": 2.0, "employee": 2.2, "merchant": 2.2, "reimbursable": 2.8, "receipt": 2.2, "spend": 2.0, "cost_center": 2.4, "approved": 2.0},
        text_keywords={"expense report": 3.5, "reimbursement": 2.8, "receipt": 2.0, "cost center": 2.2, "travel": 1.6, "per diem": 2.4},
        required_entities=["currency"],
        title_block={"style": "clean_card", "badge": "EXPENSE REVIEW", "show_period": True, "show_currency_pill": True, "subtitle_template": "Spend & Reimbursement • {row_count} entries • {currency}"},
        visual_decorations={"accent_color": "#7C3AED", "header_border": "subtle_gray", "zebra_striping": True, "highlight_anomalies": True, "callout_icon": "receipt"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "below_header", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 4},
    ),
    ScenarioRule(
        scenario=Scenario.INVENTORY_STOCK,
        category=Category.OPERATIONS,
        column_keywords={"stock": 3.0, "inventory": 3.0, "warehouse": 2.6, "sku": 2.4, "reorder_point": 3.2, "on_hand": 3.0, "available": 2.0, "bin": 2.0, "batch": 1.8, "lot_number": 2.2},
        text_keywords={"inventory": 2.8, "stock level": 2.6, "warehouse": 2.2, "reorder": 2.4, "out of stock": 2.8, "on hand": 2.4, "sku": 1.8},
        required_entities=[],
        title_block={"style": "ops_grid", "badge": "INVENTORY SNAPSHOT", "show_period": False, "show_currency_pill": False, "subtitle_template": "Stock & Warehouse Coverage • {row_count} SKUs"},
        visual_decorations={"accent_color": "#B45309", "header_border": "solid_2px", "zebra_striping": True, "highlight_anomalies": True, "callout_icon": "boxes"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "top_right", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 4},
    ),
    ScenarioRule(
        scenario=Scenario.KPI_TELEMETRY,
        category=Category.ANALYTICS,
        column_keywords={"metric": 2.6, "kpi": 3.2, "value": 1.6, "target": 2.4, "delta": 2.2, "timestamp": 2.4, "latency": 2.5, "error_rate": 2.6, "throughput": 2.4, "uptime": 2.2, "score": 1.8},
        text_keywords={"kpi": 2.8, "telemetry": 3.0, "benchmark": 2.2, "sla": 2.4, "threshold": 2.0, "percentile": 2.2, "performance": 1.6},
        required_entities=[],
        title_block={"style": "telemetry_bar", "badge": "KPI TELEMETRY", "show_period": True, "show_currency_pill": False, "subtitle_template": "Metric & Threshold Monitor • {row_count} observations"},
        visual_decorations={"accent_color": "#0284C7", "header_border": "accent_bar", "zebra_striping": False, "highlight_anomalies": True, "callout_icon": "activity"},
        placement_rules={"kpi_cards_position": "top", "anomaly_banner_position": "inline_summary", "table_position": "main", "footnotes_position": "bottom", "max_kpi_cards": 6},
    ),
    ScenarioRule(
        scenario=Scenario.RAW_DOCUMENT,
        category=Category.GENERAL,
        column_keywords={},
        text_keywords={},
        required_entities=[],
        title_block={"style": "minimal_editorial", "badge": "DOCUMENT EXTRACT", "show_period": True, "show_currency_pill": True, "subtitle_template": "Extracted Entities & Signals"},
        visual_decorations={"accent_color": "#475569", "header_border": "subtle_gray", "zebra_striping": False, "highlight_anomalies": True, "callout_icon": "file-text"},
        placement_rules={"kpi_cards_position": "none", "anomaly_banner_position": "below_header", "table_position": "secondary", "footnotes_position": "bottom", "max_kpi_cards": 2},
    ),
]
ORDER_ID_PATTERNS: List[re.Pattern[str]] = [
    re.compile(r"\b(?:ORD|PO|SO|ORDER|PUR)[-_:#]?\s*([A-Z0-9]{4,18})\b", re.IGNORECASE),
    re.compile(r"\b[A-Z]{2,4}-\d{4,10}\b"),
]
INVOICE_PATTERNS: List[re.Pattern[str]] = [
    re.compile(r"\b(?:INV|INVOICE|BILL|FAC)[-_:#]?\s*([A-Z0-9]{3,18})\b", re.IGNORECASE),
]
CURRENCY_SYMBOL_MAP: Dict[str, str] = {
    "$": "USD", "US$": "USD", "USD": "USD", "€": "EUR", "EUR": "EUR",
    "£": "GBP", "GBP": "GBP", "¥": "JPY", "JPY": "JPY", "CNY": "CNY",
    "RMB": "CNY", "CHF": "CHF", "CAD": "CAD", "AUD": "AUD", "TJS": "TJS",
    "с.": "TJS", "RUB": "RUB", "₽": "RUB", "AED": "AED", "INR": "INR", "₹": "INR",
}
CURRENCY_REGEX = re.compile(
    r"(?<!\w)(US\$|[$€£¥₽₹]|USD|EUR|GBP|JPY|CNY|RMB|CHF|CAD|AUD|TJS|RUB|AED|INR)(?!\w)",
    re.IGNORECASE,
)
DATE_PATTERNS: List[Tuple[re.Pattern[str], List[str]]] = [
    (re.compile(r"\b\d{4}-\d{2}-\d{2}\b"), ["%Y-%m-%d"]),
    (re.compile(r"\b\d{2}/\d{2}/\d{4}\b"), ["%m/%d/%Y", "%d/%m/%Y"]),
    (re.compile(r"\b\d{2}-\d{2}-\d{4}\b"), ["%d-%m-%Y", "%m-%d-%Y"]),
    (re.compile(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},?\s+\d{4}\b", re.IGNORECASE), ["%b %d, %Y", "%B %d, %Y", "%b %d %Y", "%B %d %Y"]),
]
def _normalize_token(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", name.strip().lower()).strip("_")
def _try_parse_float(value: Any) -> Optional[float]:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(value) else None
    text = str(value).strip()
    if not text:
        return None
    cleaned = CURRENCY_REGEX.sub("", text).replace(",", "").strip()
    if cleaned.startswith("(") and cleaned.endswith(")"):
        cleaned = "-" + cleaned[1:-1].strip()
    try:
        num = float(cleaned)
        return num if math.isfinite(num) else None
    except ValueError:
        return None
def _try_parse_date(value: Any, formats: Sequence[str]) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if not text:
        return None
    for fmt in formats:
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None
def profile_columns(columns: Sequence[str], rows: Sequence[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    profiles: Dict[str, Dict[str, Any]] = {}
    total_rows = len(rows)
    for col in columns:
        norm = _normalize_token(col)
        raw_vals = [r.get(col) for r in rows]
        non_null = [v for v in raw_vals if v is not None and str(v).strip() != ""]
        null_count = total_rows - len(non_null)
        null_ratio = (null_count / total_rows) if total_rows > 0 else 0.0
        numeric_vals = [n for v in non_null if (n := _try_parse_float(v)) is not None]
        is_numeric = len(non_null) > 0 and (len(numeric_vals) / len(non_null)) >= 0.75
        stats: Dict[str, Any] = {}
        if is_numeric and numeric_vals:
            stats = {
                "min": min(numeric_vals), "max": max(numeric_vals), "sum": sum(numeric_vals),
                "mean": statistics.mean(numeric_vals), "negative_count": sum(1 for x in numeric_vals if x < 0),
                "zero_count": sum(1 for x in numeric_vals if x == 0),
            }
            inferred_type = "numeric"
        else:
            inferred_type = "text" if non_null else "empty"
        profiles[col] = {
            "normalized_name": norm, "inferred_type": inferred_type, "non_null_count": len(non_null),
            "null_count": null_count, "null_ratio": round(null_ratio, 4),
            "distinct_count": len({str(v).strip() for v in non_null}), "stats": stats,
        }
    return profiles
def extract_metadata_and_anomalies(
    columns: Sequence[str], rows: Sequence[Dict[str, Any]], raw_text: str, column_profile: Dict[str, Dict[str, Any]]
) -> ExtractedMetadata:
    order_ids: List[str] = []
    invoice_numbers: List[str] = []
    currency_counter: Counter[str] = Counter()
    parsed_dates: List[str] = []
    totals_detected: List[float] = []
    anomalies: List[Anomaly] = []
    seen_orders, seen_invoices = set(), set()
    seen_row_sigs: Counter[str] = Counter()
    def _add_order(val: str) -> None:
        clean = val.strip().upper()
        if clean and clean not in seen_orders:
            seen_orders.add(clean)
            order_ids.append(clean)
    def _add_invoice(val: str) -> None:
        clean = val.strip().upper()
        if clean and clean not in seen_invoices:
            seen_invoices.add(clean)
            invoice_numbers.append(clean)
    def _record_currencies(text: str) -> None:
        for match in CURRENCY_REGEX.findall(text):
            mapped = CURRENCY_SYMBOL_MAP.get(match.upper()) or CURRENCY_SYMBOL_MAP.get(match)
            if mapped:
                currency_counter[mapped] += 1
    def _record_dates(text: str) -> None:
        for pattern, fmts in DATE_PATTERNS:
            for m in pattern.findall(text):
                if (iso := _try_parse_date(m, fmts)):
                    parsed_dates.append(iso)
    if raw_text:
        for pat in ORDER_ID_PATTERNS:
            for match in pat.findall(raw_text):
                tok = match if isinstance(match, str) else match[0]
                _add_order(tok if tok.upper().startswith(("ORD", "PO", "SO", "ORDER", "PUR")) else f"ORD-{tok}")
        for pat in INVOICE_PATTERNS:
            for match in pat.findall(raw_text):
                tok = match if isinstance(match, str) else match[0]
                _add_invoice(tok if tok.upper().startswith(("INV", "INVOICE", "BILL", "FAC")) else f"INV-{tok}")
        _record_currencies(raw_text)
        _record_dates(raw_text)
    total_cols = len(columns)
    for idx, row in enumerate(rows):
        row_vals_str, non_empty = [], 0
        for col in columns:
            norm = _normalize_token(col)
            val = row.get(col)
            if val is None or str(val).strip() == "":
                row_vals_str.append("")
                continue
            non_empty += 1
            text_val = str(val).strip()
            row_vals_str.append(text_val)
            _record_currencies(text_val)
            _record_dates(text_val)
            if any(k in norm for k in ("order_id", "order_no", "po_number", "po_no", "purchase_order")):
                _add_order(text_val)
            elif "order" in norm and len(text_val) <= 24 and re.match(r"^[A-Za-z0-9_-]{3,24}$", text_val):
                _add_order(text_val)
            if any(k in norm for k in ("invoice_id", "invoice_no", "invoice_number", "inv_no", "bill_no")):
                _add_invoice(text_val)
            elif "invoice" in norm and len(text_val) <= 24 and re.match(r"^[A-Za-z0-9_-]{3,24}$", text_val):
                _add_invoice(text_val)
            if any(k in norm for k in ("total", "amount", "price", "revenue", "spend", "subtotal", "balance")):
                if (num := _try_parse_float(val)) is not None:
                    totals_detected.append(num)
                    if num < 0 and "refund" not in norm and "discount" not in norm and "delta" not in norm:
                        anomalies.append(Anomaly("NEGATIVE_AMOUNT", f"Unexpected negative value in '{col}' at row {idx}.", AnomalySeverity.HIGH, col, idx, num))
        sig = "|".join(row_vals_str)
        seen_row_sigs[sig] += 1
        if seen_row_sigs[sig] == 2:
            anomalies.append(Anomaly("DUPLICATE_ROW", f"Duplicate row detected at index {idx}.", AnomalySeverity.MEDIUM, None, idx, sig[:120]))
        if total_cols >= 3 and non_empty <= max(1, total_cols // 4):
            anomalies.append(Anomaly("SPARSE_ROW", f"Row {idx} has only {non_empty}/{total_cols} populated fields.", AnomalySeverity.LOW, None, idx, non_empty))
    for col, prof in column_profile.items():
        if prof["null_ratio"] >= 0.40 and prof["inferred_type"] != "empty":
            anomalies.append(Anomaly("HIGH_NULL_RATIO", f"Column '{col}' is {prof['null_ratio']*100:.1f}% empty.", AnomalySeverity.MEDIUM, col, None, prof["null_ratio"]))
        if prof.get("stats") and prof.get("non_null_count", 0) >= 5:
            vals = [n for r in rows if (n := _try_parse_float(r.get(col))) is not None]
            if len(vals) >= 5:
                mean, stdev = statistics.mean(vals), statistics.stdev(vals)
                if stdev > 0:
                    outliers = [x for x in vals if abs(x - mean) > 3.5 * stdev]
                    if outliers:
                        anomalies.append(Anomaly("NUMERIC_OUTLIER", f"Detected {len(outliers)} outlier(s) in '{col}'.", AnomalySeverity.LOW, col, None, outliers[:3]))
    currencies = [curr for curr, _ in currency_counter.most_common()]
    primary_currency = currencies[0] if currencies else None
    if len(currencies) > 1:
        anomalies.append(Anomaly("MIXED_CURRENCIES", f"Multiple currencies detected: {', '.join(currencies)}.", AnomalySeverity.MEDIUM, None, None, currencies))
    sorted_dates = sorted(set(parsed_dates))
    date_range = (sorted_dates[0], sorted_dates[-1]) if sorted_dates else (None, None)
    return ExtractedMetadata(
        order_ids=order_ids, invoice_numbers=invoice_numbers, currencies=currencies,
        primary_currency=primary_currency, dates=sorted_dates, date_range=date_range,
        totals_detected=totals_detected, anomalies=anomalies,
    )
def score_scenarios(
    columns: Sequence[str], raw_text: str, metadata: ExtractedMetadata, rules: Sequence[ScenarioRule] = SCENARIO_RULES
) -> Tuple[ScenarioRule, float, Dict[str, float]]:
    norm_cols = [_normalize_token(c) for c in columns]
    joined_cols = " ".join(norm_cols)
    lower_text = (raw_text or "").lower()
    scores: Dict[str, float] = {}
    best_rule: Optional[ScenarioRule] = None
    best_score = -1.0
    for rule in rules:
        if rule.scenario == Scenario.RAW_DOCUMENT:
            continue
        score = 0.0
        for kw, weight in rule.column_keywords.items():
            norm_kw = _normalize_token(kw)
            if any(norm_kw == nc or norm_kw in nc or norm_kw in joined_cols for nc in norm_cols):
                score += weight
        for kw, weight in rule.text_keywords.items():
            if kw.lower() in lower_text:
                score += weight
        if "invoice_number" in rule.required_entities and metadata.invoice_numbers:
            score += 2.0
        if "order_id" in rule.required_entities and metadata.order_ids:
            score += 2.0
        if "currency" in rule.required_entities and metadata.primary_currency:
            score += 1.0
        scores[rule.scenario.value] = round(score, 3)
        if score > best_score:
            best_score, best_rule = score, rule
    fallback_rule = next(r for r in rules if r.scenario == Scenario.RAW_DOCUMENT)
    if best_rule is None or best_score < 2.0:
        scores[fallback_rule.scenario.value] = round(max(best_score, 1.0), 3)
        return fallback_rule, 0.35, scores
    confidence = round(min(0.99, max(0.40, 1.0 - math.exp(-best_score / 6.0))), 3)
    scores[fallback_rule.scenario.value] = round(1.0, 3)
    return best_rule, confidence, scores
def _render_template(template: str, row_count: int, metadata: ExtractedMetadata) -> str:
    try:
        return template.format(
            row_count=row_count, currency=metadata.primary_currency or "N/A",
            date_start=metadata.date_range[0] or "Start", date_end=metadata.date_range[1] or "End",
        )
    except KeyError:
        return template
def run_mixer(
    columns: Optional[Sequence[str]] = None, rows: Optional[Sequence[Dict[str, Any]]] = None, raw_text: str = ""
) -> MixerResult:
    safe_rows: List[Dict[str, Any]] = [dict(r) for r in (rows or [])]
    if columns:
        safe_columns = list(columns)
    else:
        col_order: List[str] = []
        seen_cols = set()
        for r in safe_rows:
            for k in r.keys():
                if k not in seen_cols:
                    seen_cols.add(k)
                    col_order.append(k)
        safe_columns = col_order
    col_profile = profile_columns(safe_columns, safe_rows)
    metadata = extract_metadata_and_anomalies(safe_columns, safe_rows, raw_text, col_profile)
    matched_rule, confidence, scores = score_scenarios(safe_columns, raw_text, metadata)
    title_block = dict(matched_rule.title_block)
    if "subtitle_template" in title_block:
        title_block["subtitle"] = _render_template(title_block.pop("subtitle_template"), len(safe_rows), metadata)
    visual_decorations = dict(matched_rule.visual_decorations)
    placement_rules = dict(matched_rule.placement_rules)
    if len(safe_rows) == 0 and placement_rules.get("table_position") == "main":
        placement_rules["table_position"] = "hidden"
    high_sev_count = sum(1 for a in metadata.anomalies if a.severity == AnomalySeverity.HIGH)
    if high_sev_count > 0:
        visual_decorations["alert_badge"] = f"{high_sev_count} High-Severity Alert(s)"
    summary = (
        f"Matched scenario '{matched_rule.scenario.value}' ({matched_rule.category.value}) "
        f"with {confidence*100:.1f}% confidence across {len(safe_rows)} rows and "
        f"{len(safe_columns)} columns; found {len(metadata.anomalies)} anomaly(ies)."
    )
    return MixerResult(
        category=matched_rule.category, scenario=matched_rule.scenario, confidence=confidence,
        scores=scores, metadata=metadata, title_block=title_block,
        visual_decorations=visual_decorations, placement_rules=placement_rules,
        column_profile=col_profile, row_count=len(safe_rows), column_count=len(safe_columns),
        summary=summary,
    )
