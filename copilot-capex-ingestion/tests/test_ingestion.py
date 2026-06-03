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


def _build_finpack_style_workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Opex Plan"
    ws["B3"] = "ARI Project #"
    ws["C3"] = "1022899"
    ws["B5"] = "Category"
    ws["C5"] = "Name"
    ws["D5"] = "Notes / Role"
    ws["F5"] = "Capex/Opex split"
    ws["G5"] = "Explanation"
    ws["H5"] = "Comments / Assumptions"
    ws["BR5"] = "Total Cost"
    ws["BV5"] = "Opex Aug"
    ws["BW5"] = "Opex Sept"
    ws["B6"] = "Programme"
    ws["C6"] = "Cushla Brown"
    ws["D6"] = "Programme Manager"
    ws["F6"] = "30/70"
    ws["G6"] = "Capex for build work"
    ws["H6"] = "Confirmed with PM"
    ws["BR6"] = 56550
    ws["BV6"] = 1000
    ws["BW6"] = 2000

    summary = wb.create_sheet("Summary")
    summary["G16"] = "Capex"
    summary["H16"] = "Opex"
    summary["F17"] = "Budget"
    summary["G17"] = 1000000
    summary["H17"] = 500000

    policy = wb.create_sheet("Tech Accounting")
    policy["A2"] = "CapEx / OpEx treatment guide"
    policy["A4"] = "Elements"
    policy["A5"] = "Design (end state)"
    policy["B5"] = "50 Opex 50 Capex"

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


class TestExcelExtractor(unittest.TestCase):
    def test_extracts_project_line_items_and_totals(self):
        content = _build_sample_workbook()
        result = extract_excel_ooxml(content, "tracker.xlsx")

        self.assertEqual(result["project"]["name"], "AI Project FY26")
        self.assertEqual(result["project"]["capex_wbse"], "052648")
        self.assertEqual(len(result["excel"]["line_items"]), 1)
        item = result["excel"]["line_items"][0]
        self.assertEqual(item["name"], "Example Person")
        self.assertEqual(item["role_notes"], "AI enablement work foundation")
        self.assertEqual(result["excel"]["totals"]["budget"], 1315131)

    def test_finpack_style_headers_and_fields(self):
        result = extract_excel_ooxml(_build_finpack_style_workbook(), "finpack-style.xlsx")
        item = result["excel"]["line_items"][0]

        self.assertEqual(item["name"], "Cushla Brown")
        self.assertEqual(item["role_notes"], "Programme Manager")
        self.assertEqual(item["stated_split"], "30/70")
        self.assertEqual(item["explanation"], "Capex for build work")
        self.assertEqual(item["comments_assumptions"], "Confirmed with PM")
        self.assertEqual(item["opex_monthly"]["Aug"], 1000)
        self.assertEqual(item["opex_monthly"]["Sept"], 2000)
        self.assertNotIn("/Opex split", item.get("capex_monthly", {}))
        self.assertIn("rationale_present", item["signals"])
        self.assertIn("stated_split_present", item["signals"])
        self.assertIn("opex_column_spend", item["signals"])

    def test_summary_totals_with_capex_opex_columns(self):
        result = extract_excel_ooxml(_build_finpack_style_workbook(), "finpack-style.xlsx")
        totals = result["excel"]["totals"]

        self.assertEqual(totals["budget_capex"], 1000000)
        self.assertEqual(totals["budget_opex"], 500000)
        self.assertEqual(totals["source_sheet"], "Summary")

    def test_policy_table_extraction(self):
        result = extract_excel_ooxml(_build_finpack_style_workbook(), "finpack-style.xlsx")
        tables = result["excel"]["policy_tables"]

        self.assertEqual(len(tables), 1)
        self.assertEqual(tables[0]["sheet"], "Tech Accounting")
        self.assertEqual(tables[0]["rows"][0]["element"], "Design (end state)")
        self.assertIn("50 Opex 50 Capex", tables[0]["rows"][0]["treatments"][0]["text"])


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
