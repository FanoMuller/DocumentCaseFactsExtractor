"""Shared constants and helpers for CaseFacts ingestion."""

from __future__ import annotations

import re
from datetime import datetime, timezone
from enum import Enum
from typing import Any

WORD_EXTENSIONS = {".doc", ".docx"}
EXCEL_OOXML_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
EXCEL_LEGACY_EXTENSIONS = {".xls"}
EXCEL_BINARY_EXTENSIONS = {".xlsb"}

SUPPORTED_EXTENSIONS = WORD_EXTENSIONS | EXCEL_OOXML_EXTENSIONS | EXCEL_LEGACY_EXTENSIONS | EXCEL_BINARY_EXTENSIONS

PROJECT_ANCHORS = (
    "project name",
    "ari project #",
    "ari project number",
    "capex wbse",
    "opex wbse",
    "wbse",
)

TOTAL_ANCHORS = ("budget", "actual", "forecast", "variance")

TOTAL_LABEL_ALIASES: dict[str, str] = {
    "budget": "budget",
    "actual": "actual",
    "actuals to date": "actual",
    "actuals": "actual",
    "forecast": "forecast",
    "variance": "variance",
}

ROW_ANCHOR_HEADERS = (
    "category",
    "name",
    "notes/role",
    "notes / role",
    "notes",
    "role",
    "total cost",
    "fy total days",
    "q4 total days",
    "comments/assumptions",
    "comments / assumptions",
    "explanation",
    "capex/opex split",
    "capex / opex split",
)

ROLE_NOTES_HEADERS = frozenset({"notes/role", "notes", "role"})
COMMENTS_HEADERS = frozenset({"comments/assumptions", "comments"})
EXPLANATION_HEADERS = frozenset({"explanation"})
STATED_SPLIT_HEADERS = frozenset({"capex/opex split"})

CAPEX_SHEET_HINTS = ("capex", "cap ex", "capital")
OPEX_SHEET_HINTS = ("opex", "op ex", "operating")
SUMMARY_SHEET_HINTS = ("summary",)
REFERENCE_SHEET_HINTS = ("sap extract", "ari rates", "recruitment", "tracker")
POLICY_SHEET_HINTS = ("tech accounting",)


class FormatPath(str, Enum):
    DOCX_NATIVE = "docx_native"
    DOC_LEGACY_DI = "doc_legacy_di"
    XLSX_OOXML = "xlsx_ooxml"
    XLSM_OOXML = "xlsm_ooxml"
    XLS_CONVERTED = "xls_converted"
    XLSB_CONVERTED = "xlsb_converted"


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def normalize_extension(file_name: str) -> str:
    if "." not in file_name:
        return ""
    return file_name.rsplit(".", 1)[-1].lower()


def extension_with_dot(file_name: str) -> str:
    ext = normalize_extension(file_name)
    return f".{ext}" if ext else ""


def is_word(file_name: str) -> bool:
    return extension_with_dot(file_name) in WORD_EXTENSIONS


def is_excel(file_name: str) -> bool:
    ext = extension_with_dot(file_name)
    return ext in EXCEL_OOXML_EXTENSIONS | EXCEL_LEGACY_EXTENSIONS | EXCEL_BINARY_EXTENSIONS


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_number(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = cell_text(value)
    if not text:
        return None
    text = text.replace(",", "").replace("$", "").replace("(", "-").replace(")", "")
    try:
        return float(text)
    except ValueError:
        return None


def normalize_label(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip().lower())


def normalize_header_label(text: str) -> str:
    """Normalize sheet header text for synonym matching (e.g. Notes / Role)."""
    label = normalize_label(text)
    return re.sub(r"\s*/\s*", "/", label)


def sheet_classification_hint(sheet_name: str) -> str:
    name = normalize_label(sheet_name)
    if any(h in name for h in CAPEX_SHEET_HINTS):
        return "capex"
    if any(h in name for h in OPEX_SHEET_HINTS):
        return "opex"
    if any(h in name for h in SUMMARY_SHEET_HINTS):
        return "summary"
    if any(h in name for h in REFERENCE_SHEET_HINTS):
        return "reference"
    if any(h in name for h in POLICY_SHEET_HINTS):
        return "policy"
    return "unknown"


def empty_case_facts(conversation_id: str, user_id: str | None = None) -> dict[str, Any]:
    return {
        "conversationId": conversation_id,
        "userId": user_id or "",
        "ingestedAt": utc_now_iso(),
        "extractionConfidence": "medium",
        "warnings": [],
        "project": {},
        "files": [],
        "excel": {
            "sheets_analyzed": [],
            "sheet_signals": [],
            "line_items": [],
            "policy_tables": [],
            "totals": {},
            "extraction_confidence": "medium",
        },
        "word_evidence": [],
        "word_full_text": "",
        "classifications": [],
    }


def merge_case_facts(base: dict[str, Any], partial: dict[str, Any]) -> dict[str, Any]:
    result = {**base, **{k: v for k, v in partial.items() if k not in base or v is not None}}
    if partial.get("files"):
        result["files"] = base.get("files", []) + partial["files"]
    if partial.get("warnings"):
        result["warnings"] = base.get("warnings", []) + partial["warnings"]
    if partial.get("word_evidence"):
        result["word_evidence"] = base.get("word_evidence", []) + partial["word_evidence"]
    if partial.get("excel"):
        excel = base.get("excel", {})
        incoming = partial["excel"]
        for key in ("sheets_analyzed", "sheet_signals", "line_items", "policy_tables"):
            if incoming.get(key):
                excel[key] = excel.get(key, []) + incoming[key]
        if incoming.get("totals"):
            excel["totals"] = {**excel.get("totals", {}), **incoming["totals"]}
        if incoming.get("extraction_confidence"):
            excel["extraction_confidence"] = incoming["extraction_confidence"]
        result["excel"] = excel
    if partial.get("project"):
        result["project"] = {**base.get("project", {}), **partial["project"]}
    return result
