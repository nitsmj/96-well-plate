"""Core spreadsheet parsing, blank subtraction, and PDF report logic."""

from __future__ import annotations

import csv
import datetime
import io
import math
import statistics
from typing import Any

import openpyxl
import xlrd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROLE_COLORS = {
    "sample": colors.HexColor("#E6F4F1"),
    "blank": colors.HexColor("#FEF3C7"),
    "control": colors.HexColor("#DBEAFE"),
    "standard": colors.HexColor("#EDE9FE"),
    "empty": colors.HexColor("#F8FAFC"),
}

ROLE_BORDERS = {
    "sample": colors.HexColor("#0D9488"),
    "blank": colors.HexColor("#D97706"),
    "control": colors.HexColor("#2563EB"),
    "standard": colors.HexColor("#7C3AED"),
    "empty": colors.HexColor("#CBD5E1"),
}


def index_to_alpha(index: int) -> str:
    """Convert 0-based index to Excel/plate letters (0->A, 25->Z, 26->AA)."""
    if index < 0:
        raise ValueError("Index must be non-negative")
    result = []
    n = index
    while True:
        n, rem = divmod(n, 26)
        result.append(chr(ord("A") + rem))
        if n == 0:
            break
        n -= 1
    return "".join(reversed(result))


def well_id_for(row_idx: int, col_idx: int) -> str:
    """Return plate well identifier such as A1 or H12."""
    return f"{index_to_alpha(row_idx)}{col_idx + 1}"


def parse_float(value: Any) -> float | None:
    """Parse a numeric value into float, returning None if blank or non-numeric."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        f = float(value)
        return None if (math.isnan(f) or math.isinf(f)) else f
    text = str(value).strip()
    if not text:
        return None
    try:
        f = float(text.replace(",", ""))
        return None if (math.isnan(f) or math.isinf(f)) else f
    except ValueError:
        return None


def _clean_cell(val: Any) -> str | int | float:
    """Normalize spreadsheet cell values for JSON serialization."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if val.is_integer():
            return int(val)
        return round(val, 8)
    if isinstance(val, (datetime.datetime, datetime.date, datetime.time)):
        return val.isoformat()
    return str(val).strip()


def _trim_matrix(matrix: list[list[Any]], max_rows: int, max_cols: int) -> tuple[list[list[Any]], bool]:
    """Trim trailing empty rows/columns while keeping row/col indices aligned to A1."""
    truncated = len(matrix) > max_rows or any(len(r) > max_cols for r in matrix)
    bounded = [row[:max_cols] for row in matrix[:max_rows]]

    last_non_empty_row = -1
    last_non_empty_col = -1
    for r_idx, row in enumerate(bounded):
        for c_idx, cell in enumerate(row):
            if cell != "" and cell is not None:
                if r_idx > last_non_empty_row:
                    last_non_empty_row = r_idx
                if c_idx > last_non_empty_col:
                    last_non_empty_col = c_idx

    if last_non_empty_row < 0 or last_non_empty_col < 0:
        return [], truncated

    trimmed = []
    for r_idx in range(last_non_empty_row + 1):
        row = bounded[r_idx]
        padded = list(row) + [""] * max(0, (last_non_empty_col + 1) - len(row))
        trimmed.append(padded[: last_non_empty_col + 1])
    return trimmed, truncated


def inspect_spreadsheet_bytes(
    file_bytes: bytes,
    filename: str,
    max_rows: int = 200,
    max_cols: int = 50,
) -> dict[str, Any]:
    """Parse an Excel (.xlsx, .xlsm, .xls) or CSV/TSV file and return sheet previews."""
    lower = filename.lower()
    sheets_out: list[dict[str, Any]] = []

    if lower.endswith((".xlsx", ".xlsm")):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                raw_rows: list[list[Any]] = []
                for idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if idx >= max_rows:
                        raw_rows.append([])  # trigger truncated detection
                        break
                    raw_rows.append([_clean_cell(c) for c in row[: max_cols + 1]])
                trimmed, truncated = _trim_matrix(raw_rows, max_rows, max_cols)
                sheets_out.append(
                    {
                        "name": name,
                        "rows": len(trimmed),
                        "cols": len(trimmed[0]) if trimmed else 0,
                        "data": trimmed,
                        "truncated": truncated,
                    }
                )
        finally:
            wb.close()

    elif lower.endswith(".xls"):
        wb = xlrd.open_workbook(file_contents=file_bytes)
        for sheet_idx in range(wb.nsheets):
            ws = wb.sheet_by_index(sheet_idx)
            raw_rows = []
            for r in range(min(ws.nrows, max_rows + 1)):
                row_vals = []
                for c in range(min(ws.ncols, max_cols + 1)):
                    cell = ws.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        dt = xlrd.xldate_as_datetime(cell.value, wb.datemode)
                        row_vals.append(dt.isoformat())
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        row_vals.append(str(bool(cell.value)))
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        row_vals.append("")
                    else:
                        row_vals.append(_clean_cell(cell.value))
                raw_rows.append(row_vals)
            trimmed, truncated = _trim_matrix(raw_rows, max_rows, max_cols)
            sheets_out.append(
                {
                    "name": ws.name,
                    "rows": len(trimmed),
                    "cols": len(trimmed[0]) if trimmed else 0,
                    "data": trimmed,
                    "truncated": truncated,
                }
            )

    elif lower.endswith((".csv", ".tsv", ".txt")):
        text = file_bytes.decode("utf-8-sig", errors="replace")
        delimiter = "\t" if lower.endswith(".tsv") else ","
        if not lower.endswith(".tsv"):
            try:
                dialect = csv.Sniffer().sniff(text[:4096], delimiters=",\t;")
                delimiter = dialect.delimiter
            except csv.Error:
                delimiter = ","
        reader = csv.reader(io.StringIO(text), delimiter=delimiter)
        raw_rows = []
        for idx, row in enumerate(reader):
            if idx >= max_rows + 1:
                raw_rows.append([])
                break
            raw_rows.append([_clean_cell(c) for c in row[: max_cols + 1]])
        trimmed, truncated = _trim_matrix(raw_rows, max_rows, max_cols)
        sheets_out.append(
            {
                "name": "Sheet1",
                "rows": len(trimmed),
                "cols": len(trimmed[0]) if trimmed else 0,
                "data": trimmed,
                "truncated": truncated,
            }
        )
    else:
        raise ValueError("Unsupported file format. Please upload .xlsx, .xlsm, .xls, .csv, or .tsv.")

    return {"filename": filename, "sheets": sheets_out}


def compute_plate_analysis(plate_state: dict[str, Any]) -> dict[str, Any]:
    """Compute blank statistics, blank-subtracted well values, and replicate summaries."""
    rows = int(plate_state.get("rows", 8))
    cols = int(plate_state.get("cols", 12))
    raw_wells: dict[str, dict[str, Any]] = plate_state.get("wells") or {}

    blank_ids: list[str] = []
    blank_values: list[float] = []

    ordered_ids: list[str] = []
    for r in range(rows):
        for c in range(cols):
            wid = well_id_for(r, c)
            ordered_ids.append(wid)
            w = raw_wells.get(wid) or {}
            role = (w.get("role") or "empty").lower()
            if role == "blank":
                blank_ids.append(wid)
                num = parse_float(w.get("rawValue"))
                if num is not None:
                    blank_values.append(num)

    blank_mean = statistics.fmean(blank_values) if blank_values else None
    blank_sd = statistics.stdev(blank_values) if len(blank_values) > 1 else (0.0 if len(blank_values) == 1 else None)

    computed_wells: dict[str, dict[str, Any]] = {}
    groups: dict[tuple[str, str, str, str], dict[str, Any]] = {}

    for wid in ordered_ids:
        src = raw_wells.get(wid) or {}
        role = (src.get("role") or "empty").lower()
        label = str(src.get("label") or "").strip()
        concentration = str(src.get("concentration") or "").strip()
        unit = str(src.get("unit") or "").strip()
        raw_num = parse_float(src.get("rawValue"))
        subtract_blank = bool(src.get("subtractBlank")) and role != "blank"

        corrected_num: float | None = None
        if subtract_blank and blank_mean is not None and raw_num is not None:
            corrected_num = raw_num - blank_mean

        # Infer active role if user filled label/raw data on an empty well without explicit role
        well_entry = {
            "id": wid,
            "role": role,
            "label": label,
            "concentration": concentration,
            "unit": unit,
            "rawValue": raw_num,
            "rawDisplay": "" if raw_num is None else f"{raw_num:g}",
            "subtractBlank": subtract_blank,
            "correctedValue": corrected_num,
            "correctedDisplay": "" if corrected_num is None else f"{corrected_num:.4f}".rstrip("0").rstrip("."),
        }
        computed_wells[wid] = well_entry

        if label or role in {"sample", "control", "standard"}:
            if label and (raw_num is not None or corrected_num is not None):
                key = (role, label, concentration, unit)
                grp = groups.setdefault(
                    key,
                    {
                        "role": role,
                        "label": label,
                        "concentration": concentration,
                        "unit": unit,
                        "wells": [],
                        "raw_vals": [],
                        "corr_vals": [],
                    },
                )
                grp["wells"].append(wid)
                if raw_num is not None:
                    grp["raw_vals"].append(raw_num)
                if corrected_num is not None:
                    grp["corr_vals"].append(corrected_num)

    replicate_summary: list[dict[str, Any]] = []
    for grp in groups.values():
        raw_vals = grp["raw_vals"]
        corr_vals = grp["corr_vals"]
        replicate_summary.append(
            {
                "role": grp["role"],
                "label": grp["label"],
                "concentration": grp["concentration"],
                "unit": grp["unit"],
                "wells": grp["wells"],
                "n": max(len(raw_vals), len(corr_vals)),
                "meanRaw": statistics.fmean(raw_vals) if raw_vals else None,
                "sdRaw": statistics.stdev(raw_vals) if len(raw_vals) > 1 else None,
                "meanCorrected": statistics.fmean(corr_vals) if corr_vals else None,
                "sdCorrected": statistics.stdev(corr_vals) if len(corr_vals) > 1 else None,
            }
        )

    return {
        "rows": rows,
        "cols": cols,
        "blankIds": blank_ids,
        "blankNumericCount": len(blank_values),
        "blankMean": blank_mean,
        "blankSd": blank_sd,
        "wells": computed_wells,
        "replicateSummary": replicate_summary,
    }


def _fmt_num(val: float | None, decimals: int = 4) -> str:
    if val is None:
        return "-"
    formatted = f"{val:.{decimals}f}"
    if "." in formatted:
        formatted = formatted.rstrip("0").rstrip(".")
    return "-0" if formatted == "-0" else formatted


def _truncate(text: str, max_chars: int) -> str:
    if len(text) <= max_chars:
        return text
    if max_chars <= 2:
        return text[:max_chars]
    return text[: max_chars - 1] + "…"


class _PlateCanvasFlowable:
    """Helper to draw the vector plate grid onto the first page of a ReportLab PDF."""

    def __init__(self, plate_state: dict[str, Any], analysis: dict[str, Any]) -> None:
        self.plate_state = plate_state
        self.analysis = analysis

    def draw(self, c: canvas.Canvas, page_w: float, page_h: float) -> None:
        margin_x = 14 * mm
        top_y = page_h - 14 * mm

        title = str(self.plate_state.get("title") or "Well Plate Assay Report").strip()
        plate_label = str(self.plate_state.get("plateLabel") or f"{self.analysis['rows'] * self.analysis['cols']}-Well Plate").strip()
        notes = str(self.plate_state.get("notes") or "").strip()
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

        # Header banner
        c.setFillColor(colors.HexColor("#0F172A"))
        c.setFont("Helvetica-Bold", 15)
        c.drawString(margin_x, top_y, title)

        c.setFillColor(colors.HexColor("#475569"))
        c.setFont("Helvetica", 9)
        meta_line = f"Layout: {plate_label} ({self.analysis['rows']} rows × {self.analysis['cols']} cols)   |   Generated: {timestamp}"
        c.drawString(margin_x, top_y - 13, meta_line)

        cursor_y = top_y - 25
        if notes:
            c.setFont("Helvetica-Oblique", 8.5)
            c.drawString(margin_x, cursor_y, f"Notes: {_truncate(notes, 130)}")
            cursor_y -= 13

        # Blank summary box
        blank_ids = self.analysis["blankIds"]
        blank_mean = self.analysis["blankMean"]
        blank_sd = self.analysis["blankSd"]
        blank_box_h = 20
        c.setFillColor(colors.HexColor("#FFFBEB"))
        c.setStrokeColor(colors.HexColor("#F59E0B"))
        c.setLineWidth(0.75)
        c.roundRect(margin_x, cursor_y - blank_box_h + 4, page_w - 2 * margin_x, blank_box_h, 3, fill=1, stroke=1)

        c.setFillColor(colors.HexColor("#92400E"))
        c.setFont("Helvetica-Bold", 8.5)
        if blank_ids:
            blank_str = ", ".join(blank_ids[:16]) + ("…" if len(blank_ids) > 16 else "")
            mean_str = _fmt_num(blank_mean) if blank_mean is not None else "No numeric values"
            sd_str = _fmt_num(blank_sd) if blank_sd is not None else "-"
            summary_txt = f"Blank Wells ({len(blank_ids)}): {blank_str}    |    Mean Blank: {mean_str}    |    SD: {sd_str}"
        else:
            summary_txt = "Blank Wells: None marked"
        c.drawString(margin_x + 7, cursor_y - 9, summary_txt)

        cursor_y -= (blank_box_h + 10)

        # Plate Grid area
        rows = self.analysis["rows"]
        cols = self.analysis["cols"]
        wells = self.analysis["wells"]

        legend_h = 22
        bottom_margin = 12 * mm + legend_h
        avail_w = page_w - 2 * margin_x
        avail_h = cursor_y - bottom_margin

        row_hdr_w = 18
        col_hdr_h = 15
        cell_gap = 2.0 if (rows <= 10 and cols <= 14) else 1.0

        cell_w = (avail_w - row_hdr_w - (cols - 1) * cell_gap) / max(cols, 1)
        cell_h = (avail_h - col_hdr_h - (rows - 1) * cell_gap) / max(rows, 1)

        grid_x = margin_x + row_hdr_w
        grid_top_y = cursor_y - col_hdr_h

        # Column headers
        c.setFillColor(colors.HexColor("#334155"))
        hdr_font = 8.5 if cols <= 14 else 6.5
        c.setFont("Helvetica-Bold", hdr_font)
        for col_idx in range(cols):
            cx = grid_x + col_idx * (cell_w + cell_gap) + cell_w / 2
            c.drawCentredString(cx, cursor_y - 10, str(col_idx + 1))

        # Row headers & cells
        for row_idx in range(rows):
            cy_top = grid_top_y - row_idx * (cell_h + cell_gap)
            cy_bottom = cy_top - cell_h

            c.setFillColor(colors.HexColor("#334155"))
            c.setFont("Helvetica-Bold", hdr_font)
            c.drawCentredString(margin_x + row_hdr_w / 2, cy_bottom + cell_h / 2 - 3, index_to_alpha(row_idx))

            for col_idx in range(cols):
                cx = grid_x + col_idx * (cell_w + cell_gap)
                wid = well_id_for(row_idx, col_idx)
                w = wells[wid]
                role = w["role"]
                fill_col = ROLE_COLORS.get(role, ROLE_COLORS["empty"])
                border_col = ROLE_BORDERS.get(role, ROLE_BORDERS["empty"])

                c.setFillColor(fill_col)
                c.setStrokeColor(border_col)
                c.setLineWidth(1.1 if role == "blank" else 0.7)
                c.roundRect(cx, cy_bottom, cell_w, cell_h, 2.5, fill=1, stroke=1)

                # Adapt font sizes to cell dimensions
                small_cell = cell_w < 46 or cell_h < 34
                id_font = 5.5 if small_cell else 6.5
                txt_font = 5.8 if small_cell else 7.0
                val_font = 6.2 if small_cell else 7.5
                max_chars = max(5, int(cell_w / (txt_font * 0.56)))

                # Well ID top-left
                c.setFillColor(colors.HexColor("#64748B"))
                c.setFont("Helvetica-Bold", id_font)
                c.drawString(cx + 2.5, cy_top - id_font - 1.5, wid)

                # Blank or Subtracted badge top-right
                if role == "blank":
                    c.setFillColor(colors.HexColor("#B45309"))
                    c.setFont("Helvetica-Bold", id_font - 0.5)
                    c.drawRightString(cx + cell_w - 2.5, cy_top - id_font - 1.5, "BLK")
                elif w["subtractBlank"]:
                    c.setFillColor(colors.HexColor("#0F766E"))
                    c.setFont("Helvetica-Bold", id_font - 0.5)
                    c.drawRightString(cx + cell_w - 2.5, cy_top - id_font - 1.5, "-BLK")

                # Label + Concentration + Value stacked cleanly
                line_y = cy_top - id_font - (8.5 if not small_cell else 7.0)
                line_step = 7.5 if small_cell else 9.2

                if w["label"] and line_y > cy_bottom + 2:
                    c.setFillColor(colors.HexColor("#0F172A"))
                    c.setFont("Helvetica-Bold", txt_font)
                    c.drawCentredString(cx + cell_w / 2, line_y, _truncate(w["label"], max_chars))
                    line_y -= line_step

                if w["concentration"] and line_y > cy_bottom + 2:
                    conc_txt = f"{w['concentration']}{(' ' + w['unit']) if w['unit'] else ''}"
                    c.setFillColor(colors.HexColor("#475569"))
                    c.setFont("Helvetica", txt_font - 0.5)
                    c.drawCentredString(cx + cell_w / 2, line_y, _truncate(conc_txt, max_chars + 2))
                    line_y -= line_step

                # Show Corrected value prominently if blank-subtracted, else Raw value
                if w["correctedValue"] is not None and line_y > cy_bottom + 2:
                    c.setFillColor(colors.HexColor("#0F766E"))
                    c.setFont("Helvetica-Bold", val_font)
                    c.drawCentredString(cx + cell_w / 2, line_y, _truncate(_fmt_num(w["correctedValue"]), max_chars + 2))
                    line_y -= (line_step - 1)
                    if w["rawValue"] is not None and line_y > cy_bottom + 1.5 and not small_cell:
                        c.setFillColor(colors.HexColor("#64748B"))
                        c.setFont("Helvetica", txt_font - 1.0)
                        c.drawCentredString(cx + cell_w / 2, line_y, f"raw {_fmt_num(w['rawValue'])}")
                elif w["rawValue"] is not None and line_y > cy_bottom + 2:
                    c.setFillColor(colors.HexColor("#1E293B"))
                    c.setFont("Helvetica-Bold", val_font)
                    c.drawCentredString(cx + cell_w / 2, line_y, _truncate(_fmt_num(w["rawValue"]), max_chars + 2))

        # Legend at bottom of page 1
        legend_y = 11 * mm
        legend_items = [
            ("Sample", "sample"),
            ("Blank (BLK)", "blank"),
            ("Control", "control"),
            ("Standard", "standard"),
            ("Empty", "empty"),
        ]
        lx = margin_x
        c.setFont("Helvetica", 8)
        for name, rkey in legend_items:
            c.setFillColor(ROLE_COLORS[rkey])
            c.setStrokeColor(ROLE_BORDERS[rkey])
            c.setLineWidth(0.8)
            c.roundRect(lx, legend_y, 10, 10, 2, fill=1, stroke=1)
            c.setFillColor(colors.HexColor("#334155"))
            c.drawString(lx + 14, legend_y + 2, name)
            lx += 75
        c.setFillColor(colors.HexColor("#0F766E"))
        c.setFont("Helvetica-Bold", 8)
        c.drawString(lx + 8, legend_y + 2, "-BLK = Blank-subtracted value shown (Raw - Mean Blank)")


def generate_plate_pdf(plate_state: dict[str, Any]) -> bytes:
    """Generate a multi-page PDF report with a visual plate map and data tables."""
    analysis = compute_plate_analysis(plate_state)
    pagesize = landscape(A4)
    page_w, page_h = pagesize

    # Page 1: vector canvas for exact plate layout
    p1_buf = io.BytesIO()
    c = canvas.Canvas(p1_buf, pagesize=pagesize)
    _PlateCanvasFlowable(plate_state, analysis).draw(c, page_w, page_h)
    c.showPage()
    c.save()

    # Build data tables (Page 2+) using Platypus, then merge? Or draw Page 1 directly on first page of SimpleDocTemplate!
    # Drawing Page 1 via a dedicated canvas + Page 2+ via SimpleDocTemplate is cleanly done with onFirstPage if we pass a PageBreak,
    # OR even simpler: use SimpleDocTemplate where Page 1 uses an empty Spacer + PageBreak and onFirstPage draws the vector grid!
    out_buf = io.BytesIO()
    doc = SimpleDocTemplate(
        out_buf,
        pagesize=pagesize,
        leftMargin=14 * mm,
        rightMargin=14 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title=str(plate_state.get("title") or "Well Plate Assay Report"),
    )

    styles = getSampleStyleSheet()
    h2_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        textColor=colors.HexColor("#0F172A"),
        spaceAfter=6,
        spaceBefore=4,
    )
    sub_style = ParagraphStyle(
        "SubNote",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        textColor=colors.HexColor("#475569"),
        spaceAfter=8,
    )

    from reportlab.platypus import PageBreak

    story: list[Any] = [Spacer(1, 1), PageBreak()]

    # Replicate Summary Table (if labeled wells exist)
    rep_summary = analysis["replicateSummary"]
    if rep_summary:
        story.append(Paragraph("Replicate Summary (Grouped by Label & Concentration)", h2_style))
        story.append(
            Paragraph(
                f"Mean Blank subtracted: {_fmt_num(analysis['blankMean'])} "
                f"(from {analysis['blankNumericCount']} blank well(s))",
                sub_style,
            )
        )
        rep_rows = [["Role", "Label", "Concentration", "Wells", "N", "Mean Raw", "SD Raw", "Mean Blank-Subtracted", "SD Corrected"]]
        for item in rep_summary:
            conc = f"{item['concentration']}{(' ' + item['unit']) if item['unit'] else ''}".strip() or "-"
            rep_rows.append(
                [
                    item["role"].capitalize(),
                    item["label"],
                    conc,
                    ", ".join(item["wells"]),
                    str(item["n"]),
                    _fmt_num(item["meanRaw"]),
                    _fmt_num(item["sdRaw"]),
                    _fmt_num(item["meanCorrected"]),
                    _fmt_num(item["sdCorrected"]),
                ]
            )
        rep_table = Table(rep_rows, repeatRows=1, colWidths=[22 * mm, 46 * mm, 32 * mm, 52 * mm, 12 * mm, 24 * mm, 22 * mm, 36 * mm, 24 * mm])
        rep_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
                    ("ALIGN", (4, 1), (-1, -1), "RIGHT"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(rep_table)
        story.append(Spacer(1, 12))

    # Well-by-Well Table (only populated wells, or all if none populated)
    all_wells = list(analysis["wells"].values())
    populated = [
        w
        for w in all_wells
        if w["role"] != "empty" or w["label"] or w["concentration"] or w["rawValue"] is not None or w["subtractBlank"]
    ]
    target_wells = populated if populated else all_wells

    story.append(Paragraph(f"Well-by-Well Data ({len(target_wells)} wells)", h2_style))
    data_rows = [["Well", "Role", "Label", "Concentration", "Raw Value", "Subtract Blank", "Blank-Subtracted"]]
    for w in target_wells:
        conc = f"{w['concentration']}{(' ' + w['unit']) if w['unit'] else ''}".strip() or "-"
        data_rows.append(
            [
                w["id"],
                w["role"].capitalize(),
                w["label"] or "-",
                conc,
                _fmt_num(w["rawValue"]),
                "Yes" if w["subtractBlank"] else "No",
                _fmt_num(w["correctedValue"]),
            ]
        )

    data_table = Table(data_rows, repeatRows=1, colWidths=[20 * mm, 26 * mm, 76 * mm, 40 * mm, 34 * mm, 32 * mm, 40 * mm])
    data_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F172A")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
                ("ALIGN", (4, 1), (4, -1), "RIGHT"),
                ("ALIGN", (5, 1), (5, -1), "CENTER"),
                ("ALIGN", (6, 1), (6, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ]
        )
    )
    story.append(data_table)

    plate_drawer = _PlateCanvasFlowable(plate_state, analysis)

    def draw_first_page(canv: canvas.Canvas, _doc: SimpleDocTemplate) -> None:
        canv.saveState()
        plate_drawer.draw(canv, page_w, page_h)
        canv.restoreState()

    def draw_later_pages(canv: canvas.Canvas, doc_obj: SimpleDocTemplate) -> None:
        canv.saveState()
        canv.setFont("Helvetica", 8)
        canv.setFillColor(colors.HexColor("#64748B"))
        title = str(plate_state.get("title") or "Well Plate Assay Report").strip()
        canv.drawString(14 * mm, 8 * mm, title)
        canv.drawRightString(page_w - 14 * mm, 8 * mm, f"Page {doc_obj.page}")
        canv.restoreState()

    doc.build(story, onFirstPage=draw_first_page, onLaterPages=draw_later_pages)
    return out_buf.getvalue()
