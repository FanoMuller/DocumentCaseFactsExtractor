"""Tests for agent-neutral WorkbookContext read API."""

from __future__ import annotations

import unittest
from io import BytesIO

from openpyxl import Workbook

from src.workbook_reader import (
    excel_partial_to_workbook_context,
    read_workbook,
    read_workbook_batch,
)


def _build_classification_workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Capex"
    ws["B3"] = "ARI Project #"
    ws["C3"] = "1022899"
    ws["B5"] = "Category"
    ws["C5"] = "Name"
    ws["D5"] = "Notes / Role"
    ws["F5"] = "Capex/Opex split"
    ws["BR5"] = "Total Cost"
    ws["BV5"] = "Capex Aug"
    ws["B6"] = "Partner"
    ws["C6"] = "Example SoW"
    ws["D6"] = "Enablement scope"
    ws["F6"] = "100 Capex"
    ws["BR6"] = 1000
    ws["BV6"] = 500
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestWorkbookReader(unittest.TestCase):
    def test_read_workbook_classification_profile(self):
        result = read_workbook(
            _build_classification_workbook(),
            "case.xlsx",
            profile="classification",
            conversation_id="conv-1",
        )

        self.assertEqual(result["profile"], "classification")
        self.assertEqual(result["status"], "ready")
        self.assertEqual(result["conversationId"], "conv-1")
        self.assertGreater(len(result["facts"]["tables"]), 0)
        row = result["facts"]["tables"][0]["rows"][0]
        self.assertEqual(row["cells"]["name"], "Example SoW")
        self.assertEqual(row["cells"]["role_notes"], "Enablement scope")
        self.assertEqual(row["cells"]["stated_split"], "100 Capex")
        self.assertIn("rationale_row_count", result["extraction_report"])

    def test_read_workbook_tabular_omits_monthly_maps(self):
        result = read_workbook(
            _build_classification_workbook(),
            "case.xlsx",
            profile="tabular",
        )
        cells = result["facts"]["tables"][0]["rows"][0]["cells"]
        self.assertNotIn("capex_monthly", cells)

    def test_read_workbook_minimal_profile(self):
        result = read_workbook(
            _build_classification_workbook(),
            "case.xlsx",
            profile="minimal",
        )
        self.assertEqual(result["facts"]["tables"], [])
        self.assertTrue(
            any(kv["label"] == "ari project #" for kv in result["facts"]["key_values"])
        )
        self.assertEqual(result["extraction_report"]["engine"], "openpyxl_minimal")

    def test_read_workbook_batch(self):
        import base64

        payload = {
            "conversationId": "c1",
            "profile": "classification",
            "files": [
                {
                    "fileName": "case.xlsx",
                    "contentBase64": base64.b64encode(_build_classification_workbook()).decode(),
                }
            ],
        }
        out = read_workbook_batch(payload)
        self.assertEqual(len(out["workbookContexts"]), 1)
        self.assertEqual(out["errors"], [])

    def test_invalid_profile_raises(self):
        with self.assertRaises(ValueError):
            read_workbook(_build_classification_workbook(), "a.xlsx", profile="unknown")


if __name__ == "__main__":
    unittest.main()
