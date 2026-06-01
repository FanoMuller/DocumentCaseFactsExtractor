"""Trim CaseFacts JSON for prompt token guardrails."""

from __future__ import annotations

import json
from typing import Any


def trim_case_facts(
    case_facts: dict[str, Any],
    *,
    max_line_items: int = 100,
    max_word_chars: int = 80000,
) -> dict[str, Any]:
    result = json.loads(json.dumps(case_facts))
    warnings = list(result.get("warnings") or [])

    excel = result.get("excel") or {}
    line_items = excel.get("line_items") or []
    if len(line_items) > max_line_items:
        sorted_items = sorted(
            line_items,
            key=lambda item: item.get("total_cost") or 0,
            reverse=True,
        )
        excel["line_items"] = sorted_items[:max_line_items]
        warnings.append(
            f"Excel line_items trimmed from {len(line_items)} to {max_line_items} for prompt size."
        )
        result["excel"] = excel

    full_text = result.get("word_full_text") or ""
    if len(full_text) > max_word_chars:
        result["word_full_text"] = full_text[:max_word_chars]
        warnings.append(
            f"word_full_text truncated from {len(full_text)} to {max_word_chars} characters."
        )

    result["warnings"] = warnings
    return result
