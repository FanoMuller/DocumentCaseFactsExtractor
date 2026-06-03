"""Anchor-based Excel extraction for variable financial workbook layouts."""

from __future__ import annotations

import os
import re
from io import BytesIO
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .models import (
    COMMENTS_HEADERS,
    EXPLANATION_HEADERS,
    PROJECT_ANCHORS,
    ROLE_NOTES_HEADERS,
    STATED_SPLIT_HEADERS,
    TOTAL_LABEL_ALIASES,
    FormatPath,
    cell_text,
    normalize_header_label,
    normalize_label,
    parse_number,
    sheet_classification_hint,
)

CAPEX_MONTHLY_PATTERN = re.compile(
    r"^capex\s+(aug|sept|sep|oct|nov|dec|jan|feb|mar|apr|may|jun|jul)\b",
    re.IGNORECASE,
)
OPEX_MONTHLY_PATTERN = re.compile(
    r"^opex\s+(aug|sept|sep|oct|nov|dec|jan|feb|mar|apr|may|jun|jul)\b",
    re.IGNORECASE,
)
MAX_LINE_ITEMS = int(os.environ.get("CASEFACTS_MAX_LINE_ITEMS", "500"))
SCAN_MAX_ROW = 250
SCAN_MAX_COL = 120
TOTALS_SCAN_MAX_COL = 20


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
    policy_tables: list[dict[str, Any]] = []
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
        policy_tables.extend(_scan_policy_tables(sheet, max_row, max_col, sheet_name))

    workbook.close()

    if len(line_items) > MAX_LINE_ITEMS:
        warnings.append(f"Line items truncated to {MAX_LINE_ITEMS}.")
        line_items = line_items[:MAX_LINE_ITEMS]

    confidence = _confidence(project, totals, line_items, policy_tables, sheets_analyzed)

    return {
        "files": [
            {
                "fileName": file_name,
                "extension": "xlsm" if is_macro_enabled else "xlsx",
                "role": "excel_financial_model",
                "formatPath": format_path.value,
                "ingestStatus": "ready" if line_items or totals or policy_tables else "partial",
            }
        ],
        "project": project,
        "excel": {
            "sheets_analyzed": sheets_analyzed,
            "sheet_signals": sheet_signals,
            "line_items": line_items,
            "policy_tables": policy_tables,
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


def _capex_opex_columns_near_row(
    sheet: Worksheet,
    row_idx: int,
    max_col: int,
    *,
    lookback: int = 5,
) -> tuple[int | None, int | None]:
    """Find Capex/Opex column markers on this row or up to lookback rows above."""
    scan_cols = min(max_col, TOTALS_SCAN_MAX_COL)
    for offset in range(0, lookback + 1):
        check_row = row_idx - offset
        if check_row < 1:
            break
        capex_col: int | None = None
        opex_col: int | None = None
        for col_idx in range(1, scan_cols + 1):
            label = normalize_label(cell_text(sheet.cell(row=check_row, column=col_idx).value))
            if label == "capex":
                capex_col = col_idx
            elif label == "opex":
                opex_col = col_idx
        if capex_col and opex_col:
            return capex_col, opex_col
    return None, None


def _scan_totals(
    sheet: Worksheet,
    max_row: int,
    max_col: int,
    totals: dict[str, Any],
    sheet_name: str,
) -> None:
    scan_cols = min(max_col, TOTALS_SCAN_MAX_COL)
    for row in sheet.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=scan_cols):
        for cell in row:
            label = normalize_label(cell_text(cell.value))
            total_key = TOTAL_LABEL_ALIASES.get(label)
            if not total_key:
                continue

            capex_col, opex_col = _capex_opex_columns_near_row(sheet, cell.row, scan_cols)
            if capex_col and opex_col:
                capex_val = parse_number(sheet.cell(row=cell.row, column=capex_col).value)
                opex_val = parse_number(sheet.cell(row=cell.row, column=opex_col).value)
                if capex_val is not None:
                    totals[f"{total_key}_capex"] = capex_val
                if opex_val is not None:
                    totals[f"{total_key}_opex"] = opex_val
                totals["source_sheet"] = sheet_name
                totals["citation"] = f"Excel:{sheet_name}!row {cell.row}"
                continue

            value = parse_number(sheet.cell(row=cell.row, column=cell.column + 1).value)
            if value is None:
                for offset in range(2, 4):
                    value = parse_number(
                        sheet.cell(row=cell.row, column=cell.column + offset).value
                    )
                    if value is not None:
                        break
            if value is None:
                continue
            totals[total_key] = value
            totals["source_sheet"] = sheet_name
            totals["citation"] = f"Excel:{sheet_name}!row {cell.row}"


def _monthly_spend_columns(header_map: dict[str, Any]) -> tuple[list[tuple[int, str]], list[tuple[int, str]]]:
    return header_map.get("_capex_cols", []), header_map.get("_opex_cols", [])


def _month_label_from_header(header: str, prefix: str) -> str:
    text = str(header)
    for token in (f"{prefix} ", f"{prefix}"):
        if token.lower() in text.lower():
            return text.lower().split(token.lower(), 1)[-1].strip().title() or text
    return text.strip()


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
    capex_cols, opex_cols = _monthly_spend_columns(header_map)

    for row_idx in range(data_start, max_row + 1):
        name = cell_text(sheet.cell(row=row_idx, column=header_map.get("name", 0)).value) if header_map.get("name") else ""
        role_notes = _cell_at(header_map, sheet, row_idx, "role_notes")
        category = _cell_at(header_map, sheet, row_idx, "category")
        stated_split = _cell_at(header_map, sheet, row_idx, "stated_split")
        explanation = _cell_at(header_map, sheet, row_idx, "explanation")
        comments_assumptions = _cell_at(header_map, sheet, row_idx, "comments_assumptions")

        total_cost = None
        if header_map.get("total_cost"):
            total_cost = parse_number(sheet.cell(row=row_idx, column=header_map["total_cost"]).value)

        capex_monthly = _read_monthly_amounts(sheet, row_idx, capex_cols, "Capex")
        opex_monthly = _read_monthly_amounts(sheet, row_idx, opex_cols, "Opex")

        has_rationale = any([role_notes, stated_split, explanation, comments_assumptions])
        if not any([name, role_notes, category, total_cost, capex_monthly, opex_monthly, has_rationale]):
            continue
        if not name and not role_notes and not has_rationale:
            continue
        if total_cost is None and not capex_monthly and not opex_monthly and not has_rationale:
            continue

        signals: list[str] = []
        hint = sheet_classification_hint(sheet_name)
        if hint == "capex":
            signals.append("sheet_name_capex")
        elif hint == "opex":
            signals.append("sheet_name_opex")
        if capex_monthly:
            signals.append("capex_column_spend")
        if opex_monthly:
            signals.append("opex_column_spend")
        if total_cost is not None:
            signals.append("total_cost_present")
        if stated_split:
            signals.append("stated_split_present")
        if has_rationale:
            signals.append("rationale_present")
        if "sow" in normalize_label(name + " " + role_notes):
            signals.append("sow_reference")

        item: dict[str, Any] = {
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
        if opex_monthly:
            item["opex_monthly"] = opex_monthly
        if stated_split:
            item["stated_split"] = stated_split
        if explanation:
            item["explanation"] = explanation
        if comments_assumptions:
            item["comments_assumptions"] = comments_assumptions

        items.append(item)

        if len(items) >= MAX_LINE_ITEMS:
            break

    return items


def _cell_at(header_map: dict[str, Any], sheet: Worksheet, row_idx: int, key: str) -> str:
    col = header_map.get(key)
    if not col:
        return ""
    return cell_text(sheet.cell(row=row_idx, column=col).value)


def _read_monthly_amounts(
    sheet: Worksheet,
    row_idx: int,
    columns: list[tuple[int, str]],
    prefix: str,
) -> dict[str, float]:
    monthly: dict[str, float] = {}
    for col_idx, header in columns:
        amount = parse_number(sheet.cell(row=row_idx, column=col_idx).value)
        if amount and amount != 0:
            month_label = _month_label_from_header(str(header), prefix)
            monthly[month_label] = amount
    return monthly


def _is_monthly_spend_header(header: str) -> str | None:
    """Return 'capex' or 'opex' if header is a monthly spend column; else None."""
    normalized = normalize_header_label(header)
    if "split" in normalized and "capex" in normalized and "opex" in normalized:
        return None
    if CAPEX_MONTHLY_PATTERN.match(normalized):
        return "capex"
    if OPEX_MONTHLY_PATTERN.match(normalized):
        return "opex"
    return None


def _detect_header_map(sheet: Worksheet, max_row: int, max_col: int) -> dict[str, Any]:
    for row_idx in range(1, min(max_row, 25) + 1):
        mapping: dict[str, Any] = {"_capex_cols": [], "_opex_cols": []}
        for col_idx in range(1, max_col + 1):
            raw_header = cell_text(sheet.cell(row=row_idx, column=col_idx).value)
            if not raw_header:
                continue
            header = normalize_header_label(raw_header)
            if header == "category":
                mapping["category"] = col_idx
            elif header == "name":
                mapping["name"] = col_idx
            elif header in ROLE_NOTES_HEADERS:
                mapping["role_notes"] = col_idx
            elif header in COMMENTS_HEADERS:
                mapping["comments_assumptions"] = col_idx
            elif header in EXPLANATION_HEADERS:
                mapping["explanation"] = col_idx
            elif header in STATED_SPLIT_HEADERS:
                mapping["stated_split"] = col_idx
            elif header == "total cost":
                mapping["total_cost"] = col_idx
            else:
                spend_kind = _is_monthly_spend_header(raw_header)
                if spend_kind == "capex":
                    mapping["_capex_cols"].append((col_idx, raw_header))
                elif spend_kind == "opex":
                    mapping["_opex_cols"].append((col_idx, raw_header))

        if mapping.get("name") or mapping.get("role_notes") or mapping.get("total_cost"):
            mapping["_header_row"] = row_idx
            return mapping

    return {}


def _scan_policy_tables(
    sheet: Worksheet,
    max_row: int,
    max_col: int,
    sheet_name: str,
) -> list[dict[str, Any]]:
    if sheet_classification_hint(sheet_name) != "policy":
        return []

    header_row: int | None = None
    for row_idx in range(1, min(max_row, 30) + 1):
        if normalize_header_label(cell_text(sheet.cell(row=row_idx, column=1).value)) == "elements":
            header_row = row_idx
            break

    if header_row is None:
        return []

    title = cell_text(sheet.cell(row=2, column=1).value)
    rows: list[dict[str, Any]] = []
    for row_idx in range(header_row + 1, min(max_row, header_row + 30) + 1):
        element = cell_text(sheet.cell(row=row_idx, column=1).value)
        if not element or normalize_label(element) in ("totals", "total", "capex", "opex"):
            continue

        treatments: list[dict[str, str]] = []
        for col_idx in range(2, min(max_col, 12) + 1):
            text = cell_text(sheet.cell(row=row_idx, column=col_idx).value)
            if not text or text.startswith("#"):
                continue
            treatments.append({"text": text})

        if not treatments:
            continue

        rows.append(
            {
                "element": element,
                "treatments": treatments,
                "citation": f"Excel:{sheet_name}!row {row_idx}",
            }
        )

    if not rows:
        return []

    return [{"sheet": sheet_name, "title": title, "rows": rows}]


def _confidence(
    project: dict[str, Any],
    totals: dict[str, Any],
    line_items: list[dict[str, Any]],
    policy_tables: list[dict[str, Any]],
    sheets: list[str],
) -> str:
    score = 0
    if project.get("name") or project.get("capex_wbse"):
        score += 1
    if totals:
        score += 1
    if line_items:
        score += 1
    if policy_tables:
        score += 1
    if any(
        item.get("role_notes")
        or item.get("stated_split")
        or item.get("explanation")
        or item.get("comments_assumptions")
        for item in line_items
    ):
        score += 1
    if len(sheets) >= 2:
        score += 1
    if score >= 4:
        return "high"
    if score >= 2:
        return "medium"
    return "low"
