"""Word document extraction (docx native, doc via Document Intelligence optional)."""

from __future__ import annotations

import os
from io import BytesIO
from typing import Any

from docx import Document

from .models import FormatPath, cell_text


def extract_docx(content: bytes, file_name: str, max_chars: int | None = None) -> dict[str, Any]:
    max_chars = max_chars or int(os.environ.get("CASEFACTS_MAX_WORD_CHARS", "120000"))
    doc = Document(BytesIO(content))
    sections: list[str] = []
    paragraphs: list[str] = []
    current_section = "Document"

    for para in doc.paragraphs:
        text = cell_text(para.text)
        if not text:
            continue
        style_name = para.style.name if para.style else ""
        if style_name.startswith("Heading"):
            current_section = text
            sections.append(current_section)
        paragraphs.append(f"[{current_section}] {text}")

    for table in doc.tables:
        for row in table.rows:
            cells = [cell_text(c.text) for c in row.cells if cell_text(c.text)]
            if cells:
                paragraphs.append(f"[{current_section}] {' | '.join(cells)}")

    full_text = "\n".join(paragraphs)
    truncated = len(full_text) > max_chars
    if truncated:
        full_text = full_text[:max_chars]

    word_evidence = _heuristic_word_evidence(paragraphs, file_name)

    return {
        "files": [
            {
                "fileName": file_name,
                "extension": "docx",
                "role": "word_business_case",
                "formatPath": FormatPath.DOCX_NATIVE.value,
                "ingestStatus": "ready" if paragraphs else "partial",
            }
        ],
        "word_full_text": full_text,
        "word_evidence": word_evidence,
        "warnings": (
            [f"Word text truncated to {max_chars} characters."]
            if truncated
            else []
        ),
    }


def extract_doc_legacy(content: bytes, file_name: str) -> dict[str, Any]:
    """Legacy .doc requires Document Intelligence or external conversion."""
    endpoint = os.environ.get("DOCUMENT_INTELLIGENCE_ENDPOINT", "").rstrip("/")
    key = os.environ.get("DOCUMENT_INTELLIGENCE_KEY", "")

    if not endpoint or not key:
        return {
            "files": [
                {
                    "fileName": file_name,
                    "extension": "doc",
                    "role": "word_business_case",
                    "formatPath": FormatPath.DOC_LEGACY_DI.value,
                    "ingestStatus": "failed",
                    "ingestError": (
                        "Legacy .doc requires DOCUMENT_INTELLIGENCE_ENDPOINT and "
                        "DOCUMENT_INTELLIGENCE_KEY, or convert to .docx before upload."
                    ),
                }
            ],
            "warnings": ["Legacy .doc could not be processed without Document Intelligence."],
        }

    try:
        text = _document_intelligence_read(content, endpoint, key)
    except Exception as exc:  # noqa: BLE001 - surface to caller as structured error
        return {
            "files": [
                {
                    "fileName": file_name,
                    "extension": "doc",
                    "role": "word_business_case",
                    "formatPath": FormatPath.DOC_LEGACY_DI.value,
                    "ingestStatus": "failed",
                    "ingestError": str(exc),
                }
            ],
            "warnings": [f"Document Intelligence failed for .doc: {exc}"],
        }

    paragraphs = [line for line in text.splitlines() if line.strip()]
    return {
        "files": [
            {
                "fileName": file_name,
                "extension": "doc",
                "role": "word_business_case",
                "formatPath": FormatPath.DOC_LEGACY_DI.value,
                "ingestStatus": "ready" if paragraphs else "partial",
            }
        ],
        "word_full_text": text,
        "word_evidence": _heuristic_word_evidence(
            [f"[Document] {p}" for p in paragraphs],
            file_name,
        ),
    }


def _document_intelligence_read(content: bytes, endpoint: str, key: str) -> str:
    import requests

    analyze_url = f"{endpoint}/documentintelligence/documentModels/prebuilt-read:analyze?api-version=2024-11-30"
    headers = {"Ocp-Apim-Subscription-Key": key, "Content-Type": "application/octet-stream"}
    response = requests.post(analyze_url, headers=headers, data=content, timeout=120)
    response.raise_for_status()
    operation_location = response.headers.get("Operation-Location")
    if not operation_location:
        raise RuntimeError("Document Intelligence did not return Operation-Location.")

    import time

    for _ in range(60):
        poll = requests.get(operation_location, headers={"Ocp-Apim-Subscription-Key": key}, timeout=30)
        poll.raise_for_status()
        payload = poll.json()
        status = payload.get("status")
        if status == "succeeded":
            lines = []
            analyze_result = payload.get("analyzeResult", {})
            for page in analyze_result.get("pages", []):
                for line in page.get("lines", []):
                    content = line.get("content")
                    if content:
                        lines.append(content)
            return "\n".join(lines)
        if status == "failed":
            raise RuntimeError(payload.get("error", {}).get("message", "Analysis failed"))
        time.sleep(2)

    raise RuntimeError("Document Intelligence timed out.")


def _heuristic_word_evidence(paragraphs: list[str], file_name: str) -> list[dict[str, str]]:
    """Lightweight keyword-based evidence; Copilot Studio prompt should refine with LLM."""
    keywords = {
        "capitalization_criteria": ("capitaliz", "capital expenditure", "internal use software", "useful life"),
        "capex_language": ("capex", "capital project", "wbse", "asset recognition", "build phase"),
        "opex_language": ("opex", "operating expense", "run cost", "support cost", "subscription"),
        "sow_reference": ("sow", "statement of work", "purchase order", "po "),
        "project_description": ("project", "system", "platform", "initiative"),
    }
    evidence: list[dict[str, str]] = []
    seen_fields: set[str] = set()

    for paragraph in paragraphs:
        lower = paragraph.lower()
        section = "Document"
        quote = paragraph
        if paragraph.startswith("[") and "]" in paragraph:
            section, _, quote = paragraph.partition("] ")
            section = section.lstrip("[")

        for field, terms in keywords.items():
            if field in seen_fields:
                continue
            if any(term in lower for term in terms):
                evidence.append(
                    {
                        "field": field,
                        "quote": quote[:2000],
                        "section": section,
                        "source_file": file_name,
                    }
                )
                seen_fields.add(field)

    return evidence
