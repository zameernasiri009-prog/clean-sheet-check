"""
document_renderer.py
--------------------
Takes cleaned data and blueprint output from analyzer_mixer.py and renders:
- .pdf  (reportlab: headers, rules, callouts, status badges, zebra tables,
         double-ruled total rows, and page footers)
- .docx (python-docx: styled headings, shaded tables, callout panels)
- .md   (clean structured Markdown report)
- .txt  (aligned plain-text report)
"""
from __future__ import annotations

import math
import os
import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List, Optional, Sequence, Tuple

from docx import Document as DocxDocument
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)


@dataclass
class RenderConfig:
    title: str = "Automated Analysis Report"
    author: str = "Analyzer Mixer Engine"
    page_size: Tuple[float, float] = letter
    margin: float = 0.65 * inch
    max_table_rows: int = 200
    show_anomalies: bool = True
    show_metadata_grid: bool = True
    extra_notes: List[str] = field(default_factory=list)


def _safe_str(val: Any) -> str:
    return "" if val is None else str(val)


def _parse_numeric(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(val) else None
    cleaned = re.sub(r"[^0-9.-]", "", str(val).strip().replace(",", ""))
    if cleaned in ("", "-", ".", "-."):
        return None
    try:
        num = float(cleaned)
        return num if math.isfinite(num) else None
    except ValueError:
        return None


def _hex_to_color(hex_str: str, fallback: str = "#1E3A8A") -> colors.Color:
    cand = (hex_str or fallback).strip()
    if not cand.startswith("#"):
        cand = "#" + cand
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", cand):
        cand = fallback
    return colors.HexColor(cand)


def _hex_to_rgb(hex_str: str, fallback: Tuple[int, int, int] = (30, 58, 138)) -> RGBColor:
    cand = (hex_str or "").strip().lstrip("#")
    if len(cand) != 6 or not re.fullmatch(r"[0-9A-Fa-f]{6}", cand):
        return RGBColor(*fallback)
    return RGBColor(int(cand[0:2], 16), int(cand[2:4], 16), int(cand[4:6], 16))


def _normalize_blueprint(blueprint: Dict[str, Any]) -> Dict[str, Any]:
    scenario = _safe_str(blueprint.get("scenario") or "raw_document")
    category = _safe_str(blueprint.get("category") or "general")
    confidence = float(blueprint.get("confidence") or 0.5)
    summary = _safe_str(blueprint.get("summary") or "Analysis completed.")
    title_block = dict(blueprint.get("title_block") or {})
    visuals = dict(blueprint.get("visual_decorations") or {})
    placement = dict(blueprint.get("placement_rules") or {})
    metadata = dict(blueprint.get("metadata") or {})
    col_profile = dict(blueprint.get("column_profile") or {})
    badge = _safe_str(title_block.get("badge") or scenario.replace("_", " ").upper())
    subtitle = _safe_str(
        title_block.get("subtitle") or f"{category.title()} • Confidence {confidence * 100:.1f}%"
    )
    accent_hex = _safe_str(visuals.get("accent_color") or "#1E3A8A")
    zebra = bool(visuals.get("zebra_striping", True))
    alert_badge = _safe_str(visuals.get("alert_badge") or "")
    return {
        "scenario": scenario,
        "category": category,
        "confidence": confidence,
        "summary": summary,
        "badge": badge,
        "subtitle": subtitle,
        "accent_hex": accent_hex,
        "zebra": zebra,
        "alert_badge": alert_badge,
        "placement": placement,
        "metadata": metadata,
        "col_profile": col_profile,
    }


def _compute_totals_row(
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    col_profile: Dict[str, Dict[str, Any]],
) -> Optional[List[str]]:
    if not columns or not rows:
        return None
    numeric_cols: Dict[str, float] = {}
    for col in columns:
        prof = col_profile.get(col, {})
        inferred = prof.get("inferred_type")
        norm = col.strip().lower()
        if (
            any(tok in norm for tok in ("id", "code", "sku", "year", "zip", "phone", "date"))
            and inferred != "numeric"
        ):
            continue
        vals = [n for r in rows if (n := _parse_numeric(r.get(col))) is not None]
        if inferred == "numeric" or (len(rows) > 0 and len(vals) / len(rows) >= 0.75):
            if vals:
                numeric_cols[col] = sum(vals)
    if not numeric_cols:
        return None
    total_row: List[str] = []
    labeled = False
    for col in columns:
        if col in numeric_cols:
            val = numeric_cols[col]
            total_row.append(f"{val:,.2f}" if abs(val - round(val)) > 1e-6 else f"{val:,.0f}")
        elif not labeled:
            total_row.append("TOTAL")
            labeled = True
        else:
            total_row.append("")
    if total_row and total_row[0] == "":
        total_row[0] = "TOTAL"
    return total_row


def _metadata_summary_items(metadata: Dict[str, Any]) -> List[Tuple[str, str]]:
    items: List[Tuple[str, str]] = []
    primary_curr = metadata.get("primary_currency")
    currencies = metadata.get("currencies") or []
    if primary_curr or currencies:
        c_str = ", ".join(str(c) for c in currencies) if currencies else str(primary_curr)
        items.append(
            (
                "Currency",
                f"{primary_curr or c_str} ({c_str})" if primary_curr and len(currencies) > 1 else c_str,
            )
        )
    date_range = metadata.get("date_range") or (None, None)
    if isinstance(date_range, (list, tuple)) and len(date_range) == 2 and (date_range[0] or date_range[1]):
        items.append(("Date Range", f"{date_range[0] or 'N/A'} to {date_range[1] or 'N/A'}"))
    invoices = metadata.get("invoice_numbers") or []
    if invoices:
        items.append(("Invoices", ", ".join(str(x) for x in invoices[:8])))
    orders = metadata.get("order_ids") or []
    if orders:
        items.append(("Order IDs", ", ".join(str(x) for x in orders[:8])))
    totals = metadata.get("totals_detected") or []
    if totals:
        items.append(("Detected Totals", f"{len(totals)} values (sum: {sum(totals):,.2f})"))
    return items


class _NumberedCanvas:
    def __init__(self, footer_text: str, accent_color: colors.Color) -> None:
        self.footer_text = footer_text
        self.accent_color = accent_color

    def draw(self, canvas: Any, doc: Any) -> None:
        canvas.saveState()
        width, _ = doc.pagesize
        y = 0.42 * inch
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.setLineWidth(0.6)
        canvas.line(doc.leftMargin, y + 10, width - doc.rightMargin, y + 10)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawString(doc.leftMargin, y, self.footer_text)
        canvas.drawRightString(width - doc.rightMargin, y, f"Page {canvas.getPageNumber()}")
        canvas.restoreState()


def render_pdf(
    output_path: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
    config: Optional[RenderConfig] = None,
) -> str:
    cfg = config or RenderConfig()
    bp = _normalize_blueprint(blueprint)
    accent = _hex_to_color(bp["accent_hex"])
    light_tint = colors.HexColor("#F8FAFC")
    callout_bg = colors.HexColor("#EFF6FF")
    border_gray = colors.HexColor("#CBD5E1")
    dark_text = colors.HexColor("#0F172A")
    muted_text = colors.HexColor("#475569")
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "DocTitle",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=18,
        leading=22,
        textColor=dark_text,
        spaceAfter=4,
    )
    sub_style = ParagraphStyle(
        "DocSub",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9.5,
        leading=13,
        textColor=muted_text,
        spaceAfter=8,
    )
    sec_style = ParagraphStyle(
        "SecHead",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=11.5,
        leading=15,
        textColor=accent,
        spaceBefore=10,
        spaceAfter=5,
    )
    body_style = ParagraphStyle(
        "BodyCopy",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=dark_text,
    )
    callout_style = ParagraphStyle(
        "CalloutCopy",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=13,
        textColor=dark_text,
    )

    footer_helper = _NumberedCanvas(
        f"{cfg.title} • {bp['badge']} • Generated {datetime.now().strftime('%Y-%m-%d')}",
        accent,
    )
    doc = BaseDocTemplate(
        output_path,
        pagesize=cfg.page_size,
        leftMargin=cfg.margin,
        rightMargin=cfg.margin,
        topMargin=cfg.margin,
        bottomMargin=cfg.margin + 0.15 * inch,
    )
    frame = Frame(
        doc.leftMargin,
        doc.bottomMargin,
        doc.width,
        doc.height,
        id="normal_frame",
        topPadding=0,
        bottomPadding=0,
        leftPadding=0,
        rightPadding=0,
    )
    doc.addPageTemplates([PageTemplate(id="main_template", frames=[frame], onPage=footer_helper.draw)])

    story: List[Any] = []
    badge_text = f"[{bp['badge']}]" + (f"  •  ALERT: {bp['alert_badge']}" if bp["alert_badge"] else "")
    badge_style = ParagraphStyle(
        "BadgeStyle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=8.5,
        textColor=colors.white,
        alignment=TA_LEFT,
    )
    badge_tbl = Table([[Paragraph(badge_text, badge_style)]], colWidths=[doc.width])
    badge_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), accent),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(badge_tbl)
    story.append(Spacer(1, 6))
    story.append(Paragraph(cfg.title, title_style))
    story.append(Paragraph(bp["subtitle"], sub_style))
    story.append(HRFlowable(width="100%", thickness=1.5, color=accent, spaceBefore=2, spaceAfter=10))

    callout_tbl = Table(
        [[Paragraph(f"<b>Executive Summary:</b> {bp['summary']}", callout_style)]],
        colWidths=[doc.width],
    )
    callout_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), callout_bg),
                ("LINEBEFORE", (0, 0), (0, -1), 3.5, accent),
                ("BOX", (0, 0), (-1, -1), 0.5, border_gray),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    story.append(callout_tbl)
    story.append(Spacer(1, 8))

    meta_items = _metadata_summary_items(bp["metadata"]) if cfg.show_metadata_grid else []
    if meta_items:
        story.append(Paragraph("Extracted Entities & Signals", sec_style))
        grid_rows: List[List[Paragraph]] = []
        for i in range(0, len(meta_items), 2):
            pair = meta_items[i : i + 2]
            cells = [Paragraph(f"<b>{k}:</b> {_safe_str(v)}", body_style) for k, v in pair]
            if len(cells) == 1:
                cells.append(Paragraph("", body_style))
            grid_rows.append(cells)
        meta_tbl = Table(grid_rows, colWidths=[doc.width * 0.5, doc.width * 0.5])
        meta_tbl.setStyle(
            TableStyle(
                [
                    ("GRID", (0, 0), (-1, -1), 0.5, border_gray),
                    ("BACKGROUND", (0, 0), (-1, -1), light_tint),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 7),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                    ("TOPPADDING", (0, 0), (-1, -1), 5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        story.append(meta_tbl)
        story.append(Spacer(1, 8))

    anomalies = bp["metadata"].get("anomalies") or []
    if cfg.show_anomalies and anomalies:
        story.append(Paragraph(f"Detected Anomalies ({len(anomalies)})", sec_style))
        anom_data: List[List[Any]] = [["Severity", "Code", "Field / Row", "Details"]]
        for a in anomalies[:30]:
            sev = _safe_str(a.get("severity") if isinstance(a, dict) else getattr(a, "severity", "medium")).upper()
            code = _safe_str(a.get("code") if isinstance(a, dict) else getattr(a, "code", "ANOMALY"))
            fld = _safe_str(a.get("field_name") if isinstance(a, dict) else getattr(a, "field_name", ""))
            r_idx = a.get("row_index") if isinstance(a, dict) else getattr(a, "row_index", None)
            loc = (
                f"{fld} (row {r_idx})"
                if fld and r_idx is not None
                else (fld or (f"row {r_idx}" if r_idx is not None else "-"))
            )
            msg = _safe_str(a.get("message") if isinstance(a, dict) else getattr(a, "message", ""))
            anom_data.append(
                [
                    Paragraph(f"<b>{sev}</b>", body_style),
                    Paragraph(code, body_style),
                    Paragraph(loc, body_style),
                    Paragraph(msg, body_style),
                ]
            )
        anom_tbl = Table(
            anom_data,
            colWidths=[doc.width * 0.13, doc.width * 0.22, doc.width * 0.20, doc.width * 0.45],
            repeatRows=1,
        )
        anom_cmds: List[Tuple[Any, ...]] = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.5, border_gray),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        for r_i in range(1, len(anom_data)):
            sev_txt = anom_data[r_i][0].text.upper()
            if "HIGH" in sev_txt:
                anom_cmds.append(("BACKGROUND", (0, r_i), (0, r_i), colors.HexColor("#FEE2E2")))
                anom_cmds.append(("TEXTCOLOR", (0, r_i), (0, r_i), colors.HexColor("#991B1B")))
            elif "MEDIUM" in sev_txt:
                anom_cmds.append(("BACKGROUND", (0, r_i), (0, r_i), colors.HexColor("#FEF3C7")))
                anom_cmds.append(("TEXTCOLOR", (0, r_i), (0, r_i), colors.HexColor("#92400E")))
            else:
                anom_cmds.append(("BACKGROUND", (0, r_i), (0, r_i), colors.HexColor("#E0F2FE")))
                anom_cmds.append(("TEXTCOLOR", (0, r_i), (0, r_i), colors.HexColor("#075985")))
        anom_tbl.setStyle(TableStyle(anom_cmds))
        story.append(anom_tbl)
        story.append(Spacer(1, 8))

    display_cols = list(columns) if columns else (list(rows[0].keys()) if rows else [])
    if display_cols and rows:
        story.append(Paragraph(f"Data Records ({len(rows)} rows)", sec_style))
        capped_rows = list(rows[: cfg.max_table_rows])
        totals_row = _compute_totals_row(display_cols, rows, bp["col_profile"])
        cell_style = ParagraphStyle(
            "TblCell",
            parent=styles["Normal"],
            fontName="Helvetica",
            fontSize=8,
            leading=10.5,
            textColor=dark_text,
        )
        hdr_style = ParagraphStyle(
            "TblHdr",
            parent=styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=8.5,
            leading=11,
            textColor=colors.white,
        )
        tot_style = ParagraphStyle(
            "TblTot",
            parent=styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=8.5,
            leading=11,
            textColor=dark_text,
        )
        table_matrix: List[List[Paragraph]] = [[Paragraph(_safe_str(c), hdr_style) for c in display_cols]]
        for r in capped_rows:
            table_matrix.append([Paragraph(_safe_str(r.get(c)), cell_style) for c in display_cols])
        has_totals = totals_row is not None
        if totals_row is not None:
            table_matrix.append([Paragraph(_safe_str(v), tot_style) for v in totals_row])
        col_w = doc.width / max(1, len(display_cols))
        data_tbl = Table(table_matrix, colWidths=[col_w] * len(display_cols), repeatRows=1)
        cmds: List[Tuple[Any, ...]] = [
            ("BACKGROUND", (0, 0), (-1, 0), accent),
            ("GRID", (0, 0), (-1, -1), 0.4, border_gray),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        last_data_idx = len(table_matrix) - (2 if has_totals else 1)
        if bp["zebra"]:
            for r_idx in range(1, last_data_idx + 1):
                if r_idx % 2 == 0:
                    cmds.append(("BACKGROUND", (0, r_idx), (-1, r_idx), light_tint))
        if has_totals:
            tot_idx = len(table_matrix) - 1
            cmds.append(("BACKGROUND", (0, tot_idx), (-1, tot_idx), colors.HexColor("#E2E8F0")))
            cmds.append(("LINEABOVE", (0, tot_idx), (-1, tot_idx), 1.2, dark_text))
            cmds.append(("LINEBELOW", (0, tot_idx), (-1, tot_idx), 1.8, dark_text))
        data_tbl.setStyle(TableStyle(cmds))
        story.append(data_tbl)
        if len(rows) > cfg.max_table_rows:
            story.append(Spacer(1, 4))
            story.append(Paragraph(f"Showing first {cfg.max_table_rows} of {len(rows)} rows.", sub_style))

    for note in cfg.extra_notes:
        story.append(Spacer(1, 6))
        story.append(Paragraph(f"Note: {_safe_str(note)}", sub_style))

    doc.build(story)
    return output_path


def _set_docx_cell_shading(cell: Any, fill_hex: str) -> None:
    clean_hex = fill_hex.lstrip("#")
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{clean_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_docx_table_borders(table: Any, color_hex: str = "CBD5E1", sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def render_docx(
    output_path: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
    config: Optional[RenderConfig] = None,
) -> str:
    cfg = config or RenderConfig()
    bp = _normalize_blueprint(blueprint)
    accent_rgb = _hex_to_rgb(bp["accent_hex"])
    accent_clean = bp["accent_hex"].lstrip("#") or "1E3A8A"
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    doc = DocxDocument()
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        frun = fp.add_run(f"{cfg.title}  |  {bp['badge']}  |  {datetime.now().strftime('%Y-%m-%d')}")
        frun.font.size = Pt(8.5)
        frun.font.color.rgb = RGBColor(100, 116, 139)

    badge_p = doc.add_paragraph()
    brun = badge_p.add_run(bp["badge"] + (f"  •  {bp['alert_badge']}" if bp["alert_badge"] else ""))
    brun.bold = True
    brun.font.size = Pt(9.5)
    brun.font.color.rgb = accent_rgb

    title_p = doc.add_heading(cfg.title, level=0)
    for run in title_p.runs:
        run.font.color.rgb = RGBColor(15, 23, 42)

    sub_p = doc.add_paragraph()
    srun = sub_p.add_run(bp["subtitle"])
    srun.font.size = Pt(10.5)
    srun.font.color.rgb = RGBColor(71, 85, 105)

    callout_tbl = doc.add_table(rows=1, cols=1)
    callout_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_cell = callout_tbl.cell(0, 0)
    c_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_docx_cell_shading(c_cell, "EFF6FF")
    _set_docx_table_borders(callout_tbl, color_hex=accent_clean, sz="8")
    cp = c_cell.paragraphs[0]
    c_label = cp.add_run("Executive Summary: ")
    c_label.bold = True
    c_label.font.color.rgb = accent_rgb
    c_body = cp.add_run(bp["summary"])
    c_body.font.color.rgb = RGBColor(15, 23, 42)
    doc.add_paragraph()

    meta_items = _metadata_summary_items(bp["metadata"]) if cfg.show_metadata_grid else []
    if meta_items:
        h = doc.add_heading("Extracted Entities & Signals", level=1)
        for r in h.runs:
            r.font.color.rgb = accent_rgb
        mtbl = doc.add_table(rows=len(meta_items), cols=2)
        mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_docx_table_borders(mtbl, color_hex="CBD5E1", sz="4")
        for idx, (k, v) in enumerate(meta_items):
            c0, c1 = mtbl.cell(idx, 0), mtbl.cell(idx, 1)
            _set_docx_cell_shading(c0, "F1F5F9")
            _set_docx_cell_shading(c1, "FFFFFF")
            r0 = c0.paragraphs[0].add_run(k)
            r0.bold = True
            r0.font.size = Pt(9.5)
            r1 = c1.paragraphs[0].add_run(_safe_str(v))
            r1.font.size = Pt(9.5)
        doc.add_paragraph()

    anomalies = bp["metadata"].get("anomalies") or []
    if cfg.show_anomalies and anomalies:
        h = doc.add_heading(f"Anomalies ({len(anomalies)})", level=1)
        for r in h.runs:
            r.font.color.rgb = accent_rgb
        atbl = doc.add_table(rows=min(len(anomalies), 30) + 1, cols=4)
        _set_docx_table_borders(atbl, color_hex="CBD5E1", sz="4")
        for c_i, h_txt in enumerate(["Severity", "Code", "Location", "Message"]):
            cell = atbl.cell(0, c_i)
            _set_docx_cell_shading(cell, "1E293B")
            run = cell.paragraphs[0].add_run(h_txt)
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(255, 255, 255)
        for r_i, a in enumerate(anomalies[:30], start=1):
            sev = _safe_str(a.get("severity") if isinstance(a, dict) else getattr(a, "severity", "medium")).upper()
            code = _safe_str(a.get("code") if isinstance(a, dict) else getattr(a, "code", "ANOMALY"))
            fld = _safe_str(a.get("field_name") if isinstance(a, dict) else getattr(a, "field_name", ""))
            r_idx = a.get("row_index") if isinstance(a, dict) else getattr(a, "row_index", None)
            loc = (
                f"{fld} (row {r_idx})"
                if fld and r_idx is not None
                else (fld or (f"row {r_idx}" if r_idx is not None else "-"))
            )
            msg = _safe_str(a.get("message") if isinstance(a, dict) else getattr(a, "message", ""))
            for c_i, val_txt in enumerate([sev, code, loc, msg]):
                cell = atbl.cell(r_i, c_i)
                if r_i % 2 == 0 and bp["zebra"]:
                    _set_docx_cell_shading(cell, "F8FAFC")
                run = cell.paragraphs[0].add_run(val_txt)
                run.font.size = Pt(8.5)
                if c_i == 0:
                    run.bold = True
        doc.add_paragraph()

    display_cols = list(columns) if columns else (list(rows[0].keys()) if rows else [])
    if display_cols and rows:
        h = doc.add_heading(f"Data Records ({len(rows)} rows)", level=1)
        for r in h.runs:
            r.font.color.rgb = accent_rgb
        capped_rows = list(rows[: cfg.max_table_rows])
        totals_row = _compute_totals_row(display_cols, rows, bp["col_profile"])
        extra_rows = 1 if totals_row is not None else 0
        dtbl = doc.add_table(rows=len(capped_rows) + 1 + extra_rows, cols=len(display_cols))
        _set_docx_table_borders(dtbl, color_hex="CBD5E1", sz="4")
        for c_i, col_name in enumerate(display_cols):
            cell = dtbl.cell(0, c_i)
            _set_docx_cell_shading(cell, accent_clean)
            run = cell.paragraphs[0].add_run(_safe_str(col_name))
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(255, 255, 255)
        for r_i, row_obj in enumerate(capped_rows, start=1):
            for c_i, col_name in enumerate(display_cols):
                cell = dtbl.cell(r_i, c_i)
                if bp["zebra"] and r_i % 2 == 0:
                    _set_docx_cell_shading(cell, "F8FAFC")
                run = cell.paragraphs[0].add_run(_safe_str(row_obj.get(col_name)))
                run.font.size = Pt(8.5)
        if totals_row is not None:
            tot_row_idx = len(capped_rows) + 1
            for c_i, t_val in enumerate(totals_row):
                cell = dtbl.cell(tot_row_idx, c_i)
                _set_docx_cell_shading(cell, "E2E8F0")
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="0F172A"/>'
                        f'<w:bottom w:val="double" w:sz="10" w:space="0" w:color="0F172A"/>'
                        f"</w:tcBorders>"
                    )
                )
                run = cell.paragraphs[0].add_run(_safe_str(t_val))
                run.bold = True
                run.font.size = Pt(9)

    for note in cfg.extra_notes:
        nrun = doc.add_paragraph().add_run(f"Note: {_safe_str(note)}")
        nrun.italic = True
        nrun.font.size = Pt(9)

    doc.save(output_path)
    return output_path


def render_markdown(
    output_path: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
    config: Optional[RenderConfig] = None,
) -> str:
    cfg = config or RenderConfig()
    bp = _normalize_blueprint(blueprint)
    lines: List[str] = [f"# {cfg.title}", ""]
    badge_line = (
        f"**Badge:** `{bp['badge']}` | **Category:** `{bp['category']}` "
        f"| **Confidence:** `{bp['confidence'] * 100:.1f}%`"
    )
    if bp["alert_badge"]:
        badge_line += f" | **Alert:** `{bp['alert_badge']}`"
    lines.extend([badge_line, "", f"*{bp['subtitle']}*", "", f"> **Executive Summary:** {bp['summary']}", ""])

    meta_items = _metadata_summary_items(bp["metadata"]) if cfg.show_metadata_grid else []
    if meta_items:
        lines.extend(["## Extracted Entities & Signals", "", "| Field | Value |", "| --- | --- |"])
        for k, v in meta_items:
            lines.append(f"| {k} | {_safe_str(v).replace('|', '/')} |")
        lines.append("")

    anomalies = bp["metadata"].get("anomalies") or []
    if cfg.show_anomalies and anomalies:
        lines.extend([f"## Anomalies ({len(anomalies)})", ""])
        for a in anomalies:
            sev = _safe_str(a.get("severity") if isinstance(a, dict) else getattr(a, "severity", "medium")).upper()
            code = _safe_str(a.get("code") if isinstance(a, dict) else getattr(a, "code", "ANOMALY"))
            msg = _safe_str(a.get("message") if isinstance(a, dict) else getattr(a, "message", ""))
            lines.append(f"- **[{sev}] `{code}`:** {msg}")
        lines.append("")

    display_cols = list(columns) if columns else (list(rows[0].keys()) if rows else [])
    if display_cols and rows:
        lines.extend([f"## Data Table ({len(rows)} rows)", ""])
        capped = list(rows[: cfg.max_table_rows])
        lines.append("| " + " | ".join(_safe_str(c).replace("|", "/") for c in display_cols) + " |")
        lines.append("| " + " | ".join("---" for _ in display_cols) + " |")
        for r in capped:
            row_cells = [_safe_str(r.get(c)).replace("|", "/") for c in display_cols]
            lines.append("| " + " | ".join(row_cells) + " |")
        totals_row = _compute_totals_row(display_cols, rows, bp["col_profile"])
        if totals_row is not None:
            tot_cells = [f"**{_safe_str(v)}**" if _safe_str(v) else "" for v in totals_row]
            lines.append("| " + " | ".join(tot_cells) + " |")
        lines.append("")
        if len(rows) > cfg.max_table_rows:
            lines.extend([f"*Truncated display: showing {cfg.max_table_rows} of {len(rows)} rows.*", ""])

    for note in cfg.extra_notes:
        lines.append(f"- **Note:** {_safe_str(note)}")

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines).rstrip() + "\n")
    return output_path


def render_text(
    output_path: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
    config: Optional[RenderConfig] = None,
) -> str:
    cfg = config or RenderConfig()
    bp = _normalize_blueprint(blueprint)
    width = 88
    lines: List[str] = ["=" * width, cfg.title.upper(), f"{bp['badge']}  |  {bp['subtitle']}"]
    if bp["alert_badge"]:
        lines.append(f"ALERT: {bp['alert_badge']}")
    lines.extend(["=" * width, f"SUMMARY: {bp['summary']}", "-" * width])

    meta_items = _metadata_summary_items(bp["metadata"]) if cfg.show_metadata_grid else []
    if meta_items:
        lines.append("EXTRACTED ENTITIES & SIGNALS")
        for k, v in meta_items:
            lines.append(f"  {k:<18}: {_safe_str(v)}")
        lines.append("-" * width)

    anomalies = bp["metadata"].get("anomalies") or []
    if cfg.show_anomalies and anomalies:
        lines.append(f"ANOMALIES ({len(anomalies)})")
        for a in anomalies:
            sev = _safe_str(a.get("severity") if isinstance(a, dict) else getattr(a, "severity", "medium")).upper()
            code = _safe_str(a.get("code") if isinstance(a, dict) else getattr(a, "code", "ANOMALY"))
            msg = _safe_str(a.get("message") if isinstance(a, dict) else getattr(a, "message", ""))
            lines.append(f"  [{sev:<6}] {code:<20} - {msg}")
        lines.append("-" * width)

    display_cols = list(columns) if columns else (list(rows[0].keys()) if rows else [])
    if display_cols and rows:
        capped = list(rows[: cfg.max_table_rows])
        totals_row = _compute_totals_row(display_cols, rows, bp["col_profile"])
        col_headers = [_safe_str(c) for c in display_cols]
        col_widths = [len(h) for h in col_headers]
        formatted_rows: List[List[str]] = []
        for r in capped:
            f_row = [_safe_str(r.get(c)) for c in display_cols]
            formatted_rows.append(f_row)
            for idx, cell_val in enumerate(f_row):
                col_widths[idx] = max(col_widths[idx], min(len(cell_val), 28))
        if totals_row is not None:
            for idx, t_val in enumerate(totals_row):
                col_widths[idx] = max(col_widths[idx], min(len(_safe_str(t_val)), 28))

        def _fmt_line(vals_seq: Sequence[str]) -> str:
            parts: List[str] = []
            for idx, val_s in enumerate(vals_seq):
                w = col_widths[idx]
                clipped = val_s if len(val_s) <= w else val_s[: w - 1] + "…"
                parts.append(f"{clipped:>{w}}" if _parse_numeric(val_s) is not None else f"{clipped:<{w}}")
            return "  ".join(parts)

        lines.append(f"DATA RECORDS ({len(rows)} rows)")
        hdr_line = _fmt_line(col_headers)
        lines.extend([hdr_line, "-" * len(hdr_line)])
        for f_row in formatted_rows:
            lines.append(_fmt_line(f_row))
        if totals_row is not None:
            tot_line = _fmt_line([_safe_str(v) for v in totals_row])
            lines.extend(["-" * len(tot_line), tot_line, "=" * len(tot_line)])
        lines.append("")

    for note in cfg.extra_notes:
        lines.append(f"NOTE: {_safe_str(note)}")

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines).rstrip() + "\n")
    return output_path


def render_document(
    output_path: str,
    columns: Sequence[str],
    rows: Sequence[Dict[str, Any]],
    blueprint: Dict[str, Any],
    fmt: Optional[str] = None,
    config: Optional[RenderConfig] = None,
) -> str:
    ext = (fmt or os.path.splitext(output_path)[1]).lower().lstrip(".")
    if ext == "pdf":
        return render_pdf(output_path, columns, rows, blueprint, config)
    if ext == "docx":
        return render_docx(output_path, columns, rows, blueprint, config)
    if ext in ("md", "markdown"):
        return render_markdown(output_path, columns, rows, blueprint, config)
    if ext in ("txt", "text"):
        return render_text(output_path, columns, rows, blueprint, config)
    raise ValueError(f"Unsupported output format: '{ext}'. Expected pdf, docx, md, or txt.")
