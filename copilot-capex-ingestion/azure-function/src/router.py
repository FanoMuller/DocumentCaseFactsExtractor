"""Format router: dispatches ingest by file extension."""

from __future__ import annotations

import base64
import uuid
from typing import Any

from .excel_extractor import extract_excel_ooxml, extract_xls
from .models import (
    EXCEL_BINARY_EXTENSIONS,
    EXCEL_LEGACY_EXTENSIONS,
    EXCEL_OOXML_EXTENSIONS,
    SUPPORTED_EXTENSIONS,
    WORD_EXTENSIONS,
    empty_case_facts,
    extension_with_dot,
    is_excel,
    is_word,
    merge_case_facts,
)
from .word_extractor import extract_doc_legacy, extract_docx


class UnsupportedFormatError(ValueError):
    pass


def route_file(
    file_name: str,
    content: bytes,
    *,
    conversation_id: str,
    user_id: str | None = None,
    file_id: str | None = None,
) -> dict[str, Any]:
    ext = extension_with_dot(file_name)
    if ext not in SUPPORTED_EXTENSIONS:
        raise UnsupportedFormatError(
            f"Unsupported extension '{ext}'. Supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))}"
        )

    file_id = file_id or str(uuid.uuid4())
    base = empty_case_facts(conversation_id, user_id)

    if ext == ".docx":
        partial = extract_docx(content, file_name)
    elif ext == ".doc":
        partial = extract_doc_legacy(content, file_name)
    elif ext in EXCEL_OOXML_EXTENSIONS:
        partial = extract_excel_ooxml(
            content,
            file_name,
            is_macro_enabled=(ext == ".xlsm"),
        )
    elif ext in EXCEL_LEGACY_EXTENSIONS:
        partial = extract_xls(content, file_name)
    elif ext in EXCEL_BINARY_EXTENSIONS:
        raise UnsupportedFormatError(
            ".xlsb requires conversion to .xlsx before ingest (not implemented in this release)."
        )
    else:
        raise UnsupportedFormatError(f"No handler registered for {ext}")

    if partial.get("files"):
        partial["files"][0]["fileId"] = file_id

    merged = merge_case_facts(base, partial)
    merged["extractionConfidence"] = _overall_confidence(merged)
    return merged


def route_batch(payload: dict[str, Any]) -> dict[str, Any]:
    conversation_id = payload.get("conversationId") or payload.get("conversation_id") or ""
    user_id = payload.get("userId") or payload.get("user_id")
    if not conversation_id:
        raise ValueError("conversationId is required.")

    files = payload.get("files") or []
    if not files:
        raise ValueError("At least one file is required.")

    case_facts = empty_case_facts(conversation_id, user_id)
    errors: list[dict[str, str]] = []

    word_files = []
    excel_files = []
    other_files = []

    for item in files:
        name = item.get("fileName") or item.get("name") or "upload"
        if is_word(name):
            word_files.append(item)
        elif is_excel(name):
            excel_files.append(item)
        else:
            other_files.append(item)

    if other_files:
        for item in other_files:
            name = item.get("fileName") or item.get("name") or "upload"
            errors.append({"fileName": name, "error": "Unsupported or unknown file type."})

    # Process Excel first (numeric facts), then Word (narrative evidence).
    for item in excel_files + word_files:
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
            partial = route_file(
                name,
                content,
                conversation_id=conversation_id,
                user_id=user_id,
                file_id=item.get("fileId"),
            )
            case_facts = merge_case_facts(case_facts, partial)
        except UnsupportedFormatError as exc:
            errors.append({"fileName": name, "error": str(exc)})
        except Exception as exc:  # noqa: BLE001
            errors.append({"fileName": name, "error": str(exc)})

    case_facts["extractionConfidence"] = _overall_confidence(case_facts)
    if errors:
        case_facts.setdefault("warnings", []).append(
            f"{len(errors)} file(s) failed ingest; see errors array."
        )

    return {"caseFacts": case_facts, "errors": errors}


def _overall_confidence(case_facts: dict[str, Any]) -> str:
    excel_conf = (case_facts.get("excel") or {}).get("extraction_confidence", "medium")
    has_word = bool(case_facts.get("word_full_text") or case_facts.get("word_evidence"))
    has_excel = bool((case_facts.get("excel") or {}).get("line_items"))

    if excel_conf == "high" and has_word and has_excel:
        return "high"
    if excel_conf == "low" and not has_word:
        return "low"
    return "medium"
