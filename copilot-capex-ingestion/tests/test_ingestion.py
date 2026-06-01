"""Unit tests for CaseFacts ingestion."""

from __future__ import annotations

import base64
import json
import unittest
from io import BytesIO

from openpyxl import Workbook

from src.excel_extractor import extract_excel_ooxml
from src.models import extension_with_dot, is_excel, is_word, sheet_classification_hint
from src.router import route_batch, route_file


def _build_sample_workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Capex"
    ws["A1"] = "Project Name"
    ws["B1"] = "AI Project FY26"
    ws["A2"] = "ARI Project #"
    ws["B2"] = "1022899"
    ws["A3"] = "Capex WBSE"
    ws["B3"] = "052648"
    ws["A5"] = "Category"
    ws["B5"] = "Name"
    ws["C5"] = "Notes/Role"
    ws["D5"] = "Total Cost"
    ws["E5"] = "Capex Aug"
    ws["A6"] = "Partner"
    ws["B6"] = "Example Person"
    ws["C6"] = "AI enablement work foundation"
    ws["D6"] = 69437
    ws["E6"] = 78409
    ws["A20"] = "Budget"
    ws["B20"] = 1315131
    ws["A21"] = "Actual"
    ws["B21"] = 489424
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


class TestModels(unittest.TestCase):
    def test_extension_detection(self):
        self.assertTrue(is_word("case.docx"))
        self.assertTrue(is_word("legacy.doc"))
        self.assertTrue(is_excel("model.xlsm"))
        self.assertTrue(is_excel("model.xlsx"))
        self.assertEqual(extension_with_dot("file.XLSM"), ".xlsm")

    def test_sheet_hint(self):
        self.assertEqual(sheet_classification_hint("Capex"), "capex")
        self.assertEqual(sheet_classification_hint("Opex Tracker"), "opex")


class TestExcelExtractor(unittest.TestCase):
    def test_extracts_project_line_items_and_totals(self):
        content = _build_sample_workbook()
        result = extract_excel_ooxml(content, "tracker.xlsx")

        self.assertEqual(result["project"]["name"], "AI Project FY26")
        self.assertEqual(result["project"]["capex_wbse"], "052648")
        self.assertEqual(len(result["excel"]["line_items"]), 1)
        self.assertEqual(result["excel"]["line_items"][0]["name"], "Example Person")
        self.assertEqual(result["excel"]["totals"]["budget"], 1315131)


class TestRouter(unittest.TestCase):
    def test_xlsm_uses_same_path_as_xlsx(self):
        xlsx_bytes = _build_sample_workbook()
        xlsx_result = route_file("a.xlsx", xlsx_bytes, conversation_id="c1")
        xlsm_result = route_file("a.xlsm", xlsx_bytes, conversation_id="c1")

        self.assertEqual(
            xlsx_result["excel"]["line_items"][0]["name"],
            xlsm_result["excel"]["line_items"][0]["name"],
        )
        self.assertEqual(xlsm_result["files"][0]["formatPath"], "xlsm_ooxml")

    def test_batch_splits_word_and_excel(self):
        payload = {
            "conversationId": "conv-1",
            "files": [
                {
                    "fileName": "tracker.xlsx",
                    "contentBase64": base64.b64encode(_build_sample_workbook()).decode(),
                }
            ],
        }
        result = route_batch(payload)
        self.assertIn("caseFacts", result)
        self.assertEqual(result["caseFacts"]["conversationId"], "conv-1")
        self.assertGreaterEqual(len(result["caseFacts"]["excel"]["line_items"]), 1)


if __name__ == "__main__":
    unittest.main()
