"""Agent-neutral workbook read API — wraps excel_extractor with WorkbookContext."""

from __future__ import annotations

import base64
import hashlib
import uuid
from io import BytesIO
from typing import Any

from openpyxl import load_workbook

from .excel_extractor import (
    SCAN_MAX_COL,
    SCAN_MAX_ROW,
    _scan_anchors,
    extract_excel_ooxml,
    extract_xls,
)
from .models import (
    EXCEL_LEGACY_EXTENSIONS,
    EXCEL_OOXML_EXTENSIONS,
    PROJECT_ANCHORS,
    extension_with_dot,
    normalize_label,
    sheet_classification_hint,
    utc_now_iso,
)

VALID_PROFILES = frozenset({"classification", "tabular", "minimal"})

_LINE_ITEM_CELL_KEYS = (
    "category",
    "name",
    "role_notes",
    "stated_split",
    "explanation",
    "comments_assumptions",
    "total_cost",
    "capex_monthly",
    "opex_monthly",
)

_PROJECT_KEY_LABELS = {
    "name": "project name",
    "ari_project_number": "ari project #",
    "capex_wbse": "capex wbse",
    "opex_wbse": "opex wbse",
}


class UnsupportedWorkbookFormatError(ValueError):
    pass


def read_workbook(
    content: bytes,
    file_name: str,
    *,
    profile: str = "classification",
    conversation_id: str | None = None,
    workbook_id: str | None = None,
) -> dict[str, Any]:
    """Read one Excel workbook into a WorkbookContext dict."""
    profile = (profile or "classification").strip().lower()
    if profile not in VALID_PROFILES:
        raise ValueError(
            f"Invalid profile '{profile}'. Supported: {', '.join(sorted(VALID_PROFILES))}."
        )

    ext = extension_with_dot(file_name)
    if ext not in EXCEL_OOXML_EXTENSIONS | EXCEL_LEGACY_EXTENSIONS:
        raise UnsupportedWorkbookFormatError(
            f"Unsupported Excel extension '{ext}'. Supported: "
            f"{', '.join(sorted(EXCEL_OOXML_EXTENSIONS | EXCEL_LEGACY_EXTENSIONS))}"
        )

    workbook_id = workbook_id or str(uuid.uuid4())

    if profile == "minimal":
        partial = _extract_minimal(content, file_name, ext)
    else:
        if ext in EXCEL_LEGACY_EXTENSIONS:
            partial = extract_xls(content, file_name)
        else:
            partial = extract_excel_ooxml(
                content,
                file_name,
                is_macro_enabled=(ext == ".xlsm"),
            )

    context = excel_partial_to_workbook_context(
        partial,
        file_name=file_name,
        profile=profile,
        workbook_id=workbook_id,
        conversation_id=conversation_id,
    )
    return context


def read_workbook_batch(payload: dict[str, Any]) -> dict[str, Any]:
    """Batch read workbooks from Copilot-style payload."""
    conversation_id = payload.get("conversationId") or payload.get("conversation_id") or ""
    profile = (payload.get("profile") or "classification").strip().lower()
    files = payload.get("files") or []
    if not files:
        raise ValueError("At least one file is required.")

    contexts: list[dict[str, Any]] = []
    errors: list[dict[str, str]] = []

    for item in files:
        name = item.get("fileName") or item.get("name") or "upload"
        content_b64 = item.get("contentBase64") or item.get("contentBytes") or item.get("content")
        if not content_b64:
            errors.append({"fileName": name, "error": "Missing contentBase64."})
            continue
        try:
            content = base64.b64decode(content_b64)
        except Exception as exc:  # noqa: BLE001
            errors.append({"fileName": name, "error": f"Invalid base64: {exc}"})
            continue
        try:
            ctx = read_workbook(
                content,
                name,
                profile=profile,
                conversation_id=conversation_id or None,
                workbook_id=item.get("workbookId") or item.get("fileId"),
            )
            contexts.append(ctx)
        except (UnsupportedWorkbookFormatError, ValueError) as exc:
            errors.append({"fileName": name, "error": str(exc)})
        except Exception as exc:  # noqa: BLE001
            errors.append({"fileName": name, "error": str(exc)})

    return {"workbookContexts": contexts, "errors": errors}


def excel_partial_to_workbook_context(
    partial: dict[str, Any],
    *,
    file_name: str,
    profile: str,
    workbook_id: str,
    conversation_id: str | None,
) -> dict[str, Any]:
    """Map excel_extractor / minimal scan output to WorkbookContext."""
    file_meta = (partial.get("files") or [{}])[0]
    excel = partial.get("excel") or {}
    project = partial.get("project") or {}
    warnings = list(partial.get("warnings") or [])

    status = file_meta.get("ingestStatus") or "partial"
    if status == "failed":
        return {
            "workbookId": workbook_id,
            "conversationId": conversation_id or "",
            "fileName": file_name,
            "profile": profile,
            "extractedAt": utc_now_iso(),
            "confidence": "low",
            "status": "failed",
            "warnings": warnings,
            "facts": {"key_values": [], "tables": [], "policy_matrices": [], "aggregates": {}},
            "sheets": [],
            "extraction_report": {
                "profile": profile,
                "engine": _engine_name(profile),
                "sheets_analyzed": [],
                "table_row_count": 0,
                "key_value_count": 0,
                "rationale_row_count": 0,
            },
        }

    line_items = excel.get("line_items") or []
    if profile == "tabular":
        line_items = [_tabular_row_view(item) for item in line_items]

    key_values = _project_to_key_values(project)
    tables = _line_items_to_tables(line_items)
    policy_matrices = excel.get("policy_tables") or []
    aggregates = _totals_to_aggregates(excel.get("totals") or {})
    sheets = _sheet_signals_to_sheets(excel.get("sheet_signals") or [])

    rationale_count = sum(
        1
        for item in (excel.get("line_items") or [])
        if _row_has_rationale(item)
    )

    return {
        "workbookId": workbook_id,
        "conversationId": conversation_id or "",
        "fileName": file_name,
        "profile": profile,
        "extractedAt": utc_now_iso(),
        "confidence": excel.get("extraction_confidence") or "medium",
        "status": status,
        "warnings": warnings,
        "facts": {
            "key_values": key_values,
            "tables": tables,
            "policy_matrices": policy_matrices,
            "aggregates": aggregates,
        },
        "sheets": sheets,
        "extraction_report": {
            "profile": profile,
            "engine": _engine_name(profile),
            "sheets_analyzed": excel.get("sheets_analyzed") or [],
            "table_row_count": sum(len(t.get("rows") or []) for t in tables),
            "key_value_count": len(key_values),
            "rationale_row_count": rationale_count,
        },
    }


def _engine_name(profile: str) -> str:
    if profile == "minimal":
        return "openpyxl_minimal"
    return "excel_extractor_classification"


def _extract_minimal(content: bytes, file_name: str, ext: str) -> dict[str, Any]:
    """Sheet list + label/value anchors only (no line-item tables)."""
    warnings: list[str] = []
    if ext in EXCEL_LEGACY_EXTENSIONS:
        warnings.append("Minimal profile on .xls uses full conversion; use .xlsx for faster reads.")

    try:
        if ext in EXCEL_LEGACY_EXTENSIONS:
            from .excel_extractor import convert_xls_to_ooxml_bytes

            content = convert_xls_to_ooxml_bytes(content)

        workbook = load_workbook(BytesIO(content), read_only=True, data_only=True, keep_vba=False)
    except Exception as exc:  # noqa: BLE001
        return {
            "files": [{"fileName": file_name, "ingestStatus": "failed", "ingestError": str(exc)}],
            "warnings": [f"Excel parse failed: {exc}"],
            "excel": {"extraction_confidence": "low", "sheet_signals": [], "line_items": []},
            "project": {"sources": []},
        }

    project: dict[str, Any] = {"sources": []}
    sheet_signals: list[dict[str, Any]] = []
    sheets_analyzed: list[str] = []

    for sheet_name in workbook.sheetnames:
        sheet = workbook[sheet_name]
        if sheet.sheet_state != "visible":
            continue
        max_row = min(sheet.max_row or 0, SCAN_MAX_ROW)
        max_col = min(sheet.max_column or 0, SCAN_MAX_COL)
        if max_row == 0:
            continue
        sheets_analyzed.append(sheet_name)
        sheet_signals.append(
            {
                "sheet_name": sheet_name,
                "used_rows": max_row,
                "used_cols": max_col,
                "classification_hint": sheet_classification_hint(sheet_name),
            }
        )
        _scan_anchors(sheet, max_row, max_col, project)

    workbook.close()

    confidence = "medium" if project.get("ari_project_number") or project.get("capex_wbse") else "low"
    return {
        "files": [
            {
                "fileName": file_name,
                "ingestStatus": "ready" if sheets_analyzed else "partial",
            }
        ],
        "project": project,
        "warnings": warnings,
        "excel": {
            "sheets_analyzed": sheets_analyzed,
            "sheet_signals": sheet_signals,
            "line_items": [],
            "policy_tables": [],
            "totals": {},
            "extraction_confidence": confidence,
        },
    }


def _project_to_key_values(project: dict[str, Any]) -> list[dict[str, str]]:
    key_values: list[dict[str, str]] = []
    sources = project.get("sources") or []
    source_iter = iter(sources)

    for field, label in _PROJECT_KEY_LABELS.items():
        value = project.get(field)
        if not value:
            continue
        citation = next(source_iter, f"Excel:project.{field}")
        key_values.append({"label": label, "value": str(value), "citation": citation})

    return key_values


def _line_items_to_tables(line_items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    by_sheet: dict[str, list[dict[str, Any]]] = {}
    for item in line_items:
        sheet = item.get("sheet") or "Sheet1"
        by_sheet.setdefault(sheet, []).append(item)

    tables: list[dict[str, Any]] = []
    for sheet, rows in by_sheet.items():
        columns: list[str] = []
        table_rows: list[dict[str, Any]] = []
        for item in rows:
            cells = {
                k: item[k]
                for k in _LINE_ITEM_CELL_KEYS
                if k in item and item[k] not in (None, "", {})
            }
            if item.get("signals"):
                cells["signals"] = item["signals"]
            for key in cells:
                if key not in columns:
                    columns.append(key)
            table_rows.append(
                {
                    "row_index": item.get("row_index") or 0,
                    "cells": cells,
                    "citation": item.get("citation") or f"Excel:{sheet}!row",
                }
            )
        tables.append(
            {
                "sheet": sheet,
                "table_id": f"{sheet.replace(' ', '_')}_line_items",
                "columns": columns,
                "rows": table_rows,
            }
        )
    return tables


def _totals_to_aggregates(totals: dict[str, Any]) -> dict[str, float]:
    aggregates: dict[str, float] = {}
    for key, value in totals.items():
        if key in ("source_sheet", "citation"):
            continue
        if isinstance(value, (int, float)):
            aggregates[key] = float(value)
    return aggregates


def _sheet_signals_to_sheets(signals: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        {
            "sheet_name": s.get("sheet_name", ""),
            "classification_hint": s.get("classification_hint", "unknown"),
            "used_rows": s.get("used_rows", 0),
            "used_cols": s.get("used_cols", 0),
        }
        for s in signals
    ]


def _tabular_row_view(item: dict[str, Any]) -> dict[str, Any]:
    """Drop wide monthly maps from tabular profile to reduce noise."""
    row = dict(item)
    row.pop("capex_monthly", None)
    row.pop("opex_monthly", None)
    return row


def _row_has_rationale(item: dict[str, Any]) -> bool:
    return bool(
        item.get("role_notes")
        or item.get("stated_split")
        or item.get("explanation")
        or item.get("comments_assumptions")
    )


def workbook_content_hash(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()[:16]
