"""Anchor-based Excel extraction for variable financial workbook layouts."""

from __future__ import annotations

import os
import re
from io import BytesIO
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .models import (
    PROJECT_ANCHORS,
    TOTAL_ANCHORS,
    FormatPath,
    cell_text,
    normalize_label,
    parse_number,
    sheet_classification_hint,
)

CAPEX_COLUMN_PATTERN = re.compile(r"^capex\s+\w+", re.IGNORECASE)
MAX_LINE_ITEMS = int(os.environ.get("CASEFACTS_MAX_LINE_ITEMS", "500"))
SCAN_MAX_ROW = 250
SCAN_MAX_COL = 120


def extract_excel_ooxml(
    content: bytes,
    file_name: str,
    *,
    is_macro_enabled: bool = False,
) -> dict[str, Any]:
    format_path = FormatPath.XLSM_OOXML if is_macro_enabled else FormatPath.XLSX_OOXML
    warnings: list[str] = []

    if is_macro_enabled:
        warnings.append(
            "XLSM macros are not executed; extracted values reflect last saved workbook state."
        )

    try:
        workbook = load_workbook(
            BytesIO(content),
            read_only=True,
            data_only=True,
            keep_vba=False,
        )
    except Exception as exc:  # noqa: BLE001
        return {
            "files": [
                {
                    "fileName": file_name,
                    "extension": "xlsm" if is_macro_enabled else "xlsx",
                    "role": "excel_financial_model",
                    "formatPath": format_path.value,
                    "ingestStatus": "failed",
                    "ingestError": str(exc),
                }
            ],
            "warnings": [f"Excel parse failed: {exc}"],
            "excel": {"extraction_confidence": "low"},
        }

    sheet_signals: list[dict[str, Any]] = []
    line_items: list[dict[str, Any]] = []
    project: dict[str, Any] = {"sources": []}
    totals: dict[str, Any] = {}
    sheets_analyzed: list[str] = []

    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        if sheet.sheet_state != "visible":
            continue

        max_row = min(sheet.max_row or 0, SCAN_MAX_ROW)
        max_col = min(sheet.max_column or 0, SCAN_MAX_COL)
        if max_row == 0 or max_col == 0:
            continue

        sheets_analyzed.append(sheet_name)
        sheet_signals.append(
            {
                "sheet_name": sheet_name,
                "tab_color": _tab_color(sheet),
                "used_rows": max_row,
                "used_cols": max_col,
                "classification_hint": sheet_classification_hint(sheet_name),
            }
        )

        _scan_anchors(sheet, max_row, max_col, project)
        _scan_totals(sheet, max_row, max_col, totals, sheet_name)
        line_items.extend(_scan_line_items(sheet, max_row, max_col, sheet_name))

    workbook.close()

    if len(line_items) > MAX_LINE_ITEMS:
        warnings.append(f"Line items truncated to {MAX_LINE_ITEMS}.")
        line_items = line_items[:MAX_LINE_ITEMS]

    confidence = _confidence(project, totals, line_items, sheets_analyzed)

    return {
        "files": [
            {
                "fileName": file_name,
                "extension": "xlsm" if is_macro_enabled else "xlsx",
                "role": "excel_financial_model",
                "formatPath": format_path.value,
                "ingestStatus": "ready" if line_items or totals else "partial",
            }
        ],
        "project": project,
        "excel": {
            "sheets_analyzed": sheets_analyzed,
            "sheet_signals": sheet_signals,
            "line_items": line_items,
            "totals": totals,
            "extraction_confidence": confidence,
        },
        "warnings": warnings,
    }


def convert_xls_to_ooxml_bytes(content: bytes) -> bytes:
    """Read legacy .xls via xlrd and emit minimal xlsx bytes using openpyxl."""
    import xlrd
    from openpyxl import Workbook

    book = xlrd.open_workbook(file_contents=content)
    out_wb = Workbook()
    out_wb.remove(out_wb.active)

    for sheet_index, sheet_name in enumerate(book.sheet_names()):
        xls_sheet = book.sheet_by_index(sheet_index)
        ws = out_wb.create_sheet(title=sheet_name[:31])
        for row_idx in range(xls_sheet.nrows):
            for col_idx in range(xls_sheet.ncols):
                ws.cell(row=row_idx + 1, column=col_idx + 1, value=xls_sheet.cell_value(row_idx, col_idx))

    buffer = BytesIO()
    out_wb.save(buffer)
    return buffer.getvalue()


def extract_xls(content: bytes, file_name: str) -> dict[str, Any]:
    try:
        converted = convert_xls_to_ooxml_bytes(content)
    except Exception as exc:  # noqa: BLE001
        return {
            "files": [
                {
                    "fileName": file_name,
                    "extension": "xls",
                    "role": "excel_financial_model",
                    "formatPath": FormatPath.XLS_CONVERTED.value,
                    "ingestStatus": "failed",
                    "ingestError": str(exc),
                }
            ],
            "warnings": [f"Legacy .xls conversion failed: {exc}"],
            "excel": {"extraction_confidence": "low"},
        }

    result = extract_excel_ooxml(converted, file_name, is_macro_enabled=False)
    if result.get("files"):
        result["files"][0]["extension"] = "xls"
        result["files"][0]["formatPath"] = FormatPath.XLS_CONVERTED.value
    result.setdefault("warnings", []).append("Legacy .xls converted to in-memory xlsx before extraction.")
    return result


def _tab_color(sheet: Worksheet) -> str:
    try:
        tab_color = getattr(sheet.sheet_properties, "tabColor", None)
    except AttributeError:
        return ""
    if tab_color is None:
        return ""
    rgb = getattr(tab_color, "rgb", None)
    return rgb or ""


def _scan_anchors(
    sheet: Worksheet,
    max_row: int,
    max_col: int,
    project: dict[str, Any],
) -> None:
    for row in sheet.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
        for cell in row:
            label = normalize_label(cell_text(cell.value))
            if not label or label not in PROJECT_ANCHORS:
                continue
            value_cell = sheet.cell(row=cell.row, column=cell.column + 1)
            value = cell_text(value_cell.value)
            if not value:
                continue
            citation = f"Excel:{sheet.title}!{value_cell.coordinate}"
            if label in ("project name",):
                project["name"] = value
                project.setdefault("sources", []).append(citation)
            elif label in ("ari project #", "ari project number"):
                project["ari_project_number"] = value
                project.setdefault("sources", []).append(citation)
            elif label == "capex wbse":
                project["capex_wbse"] = value
                project.setdefault("sources", []).append(citation)
            elif label == "opex wbse":
                project["opex_wbse"] = value
                project.setdefault("sources", []).append(citation)
            elif label == "wbse" and "capex_wbse" not in project:
                project["capex_wbse"] = value
                project.setdefault("sources", []).append(citation)


def _scan_totals(
    sheet: Worksheet,
    max_row: int,
    max_col: int,
    totals: dict[str, Any],
    sheet_name: str,
) -> None:
    for row in sheet.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=min(max_col, 10)):
        for cell in row:
            label = normalize_label(cell_text(cell.value))
            if label not in TOTAL_ANCHORS:
                continue
            value = parse_number(sheet.cell(row=cell.row, column=cell.column + 1).value)
            if value is None:
                continue
            totals[label] = value
            totals["source_sheet"] = sheet_name
            totals["citation"] = f"Excel:{sheet_name}!row {cell.row}"


def _scan_line_items(
    sheet: Worksheet,
    max_row: int,
    max_col: int,
    sheet_name: str,
) -> list[dict[str, Any]]:
    header_map = _detect_header_map(sheet, max_row, max_col)
    if not header_map:
        return []

    items: list[dict[str, Any]] = []
    data_start = header_map.pop("_header_row", 1) + 1

    for row_idx in range(data_start, max_row + 1):
        name = cell_text(sheet.cell(row=row_idx, column=header_map.get("name", 0)).value) if header_map.get("name") else ""
        role_notes = ""
        if header_map.get("role_notes"):
            role_notes = cell_text(sheet.cell(row=row_idx, column=header_map["role_notes"]).value)
        category = ""
        if header_map.get("category"):
            category = cell_text(sheet.cell(row=row_idx, column=header_map["category"]).value)

        total_cost = None
        if header_map.get("total_cost"):
            total_cost = parse_number(sheet.cell(row=row_idx, column=header_map["total_cost"]).value)

        capex_monthly: dict[str, float] = {}
        for col_idx, header in header_map.get("_capex_cols", []):
            amount = parse_number(sheet.cell(row=row_idx, column=col_idx).value)
            if amount and amount != 0:
                month_label = header.replace("Capex", "").strip() or header
                capex_monthly[month_label] = amount

        if not any([name, role_notes, category, total_cost, capex_monthly]):
            continue
        if not name and not role_notes:
            continue
        if total_cost is None and not capex_monthly:
            continue

        signals: list[str] = []
        hint = sheet_classification_hint(sheet_name)
        if hint == "capex":
            signals.append("sheet_name_capex")
        elif hint == "opex":
            signals.append("sheet_name_opex")
        if capex_monthly:
            signals.append("capex_column_spend")
        if total_cost is not None:
            signals.append("total_cost_present")
        if "sow" in normalize_label(name + " " + role_notes):
            signals.append("sow_reference")

        items.append(
            {
                "sheet": sheet_name,
                "row_index": row_idx,
                "category": category,
                "name": name,
                "role_notes": role_notes,
                "total_cost": total_cost,
                "capex_monthly": capex_monthly,
                "signals": signals,
                "citation": f"Excel:{sheet_name}!row {row_idx}",
            }
        )

        if len(items) >= MAX_LINE_ITEMS:
            break

    return items


def _detect_header_map(sheet: Worksheet, max_row: int, max_col: int) -> dict[str, Any]:
    for row_idx in range(1, min(max_row, 25) + 1):
        mapping: dict[str, Any] = {"_capex_cols": []}
        for col_idx in range(1, max_col + 1):
            header = normalize_label(cell_text(sheet.cell(row=row_idx, column=col_idx).value))
            if not header:
                continue
            if header == "category":
                mapping["category"] = col_idx
            elif header == "name":
                mapping["name"] = col_idx
            elif header in ("notes/role", "notes", "role"):
                mapping["role_notes"] = col_idx
            elif header == "total cost":
                mapping["total_cost"] = col_idx
            elif CAPEX_COLUMN_PATTERN.match(header) or header.startswith("capex"):
                mapping["_capex_cols"].append((col_idx, sheet.cell(row=row_idx, column=col_idx).value))

        if mapping.get("name") or mapping.get("role_notes") or mapping.get("total_cost"):
            mapping["_header_row"] = row_idx
            return mapping

    return {}


def _confidence(
    project: dict[str, Any],
    totals: dict[str, Any],
    line_items: list[dict[str, Any]],
    sheets: list[str],
) -> str:
    score = 0
    if project.get("name") or project.get("capex_wbse"):
        score += 1
    if totals:
        score += 1
    if line_items:
        score += 1
    if len(sheets) >= 2:
        score += 1
    if score >= 3:
        return "high"
    if score >= 1:
        return "medium"
    return "low"
