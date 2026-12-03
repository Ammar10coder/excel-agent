"""Offline regression tests for the browser-facing API and workbook tools."""

import io
import json
import unittest

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from excel_agent.actions import Action, Plan, execute
from excel_agent.api import app
from excel_agent.workbook import export


class ExcelAgentTests(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(app)
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.title = "Sales"
        for row in [["Category", "Price", "Qty"], ["A", 5, 2], ["B", 7, 3], ["A", 3, 4]]:
            self.sheet.append(row)
        self.sheet["A1"].font = Font(bold=True)

    def post(self, route, data, file=None):
        return self.client.post(
            f"/api/{route}", files={"file": file or ("sales.xlsx", export(self.book))}, data=data
        )

    def test_preview_export_and_confirmation(self):
        details = self.post("inspect", {}).json()["sheets"][0]
        self.assertEqual(details["headers"], ["Category", "Price", "Qty"])
        result = self.post("preview", {"instruction": "fill D2:D4 with =B2*C2"})
        self.assertEqual(result.status_code, 200, result.text)
        preview = result.json()
        request = {"tool_plan": json.dumps(preview["plan"]), "token": preview["token"]}
        result = self.post("export", request)
        self.assertEqual(result.status_code, 200, result.text)
        output = load_workbook(io.BytesIO(result.content))
        self.assertEqual(output["Sales"]["D4"].value, "=B4*C4")
        self.assertTrue(output["Sales"]["A1"].font.bold)
        self.assertIsNone(self.sheet["D4"].value)
        plan = {"actions": [{"op": "set", "sheet": "Sales", "target": "B2", "value": 8}]}
        preview = self.post("preview", {"tool_plan": json.dumps(plan)}).json()
        request = {"tool_plan": json.dumps(preview["plan"]), "token": preview["token"]}
        self.assertEqual(self.post("export", request).status_code, 409)
        self.assertEqual(self.post("export", {**request, "confirmed": True}).status_code, 200)
        plan["actions"][0]["value"] = 999
        self.assertEqual(self.post("export", {**request, "tool_plan": json.dumps(plan)}).status_code, 422)

    def test_summary_sort_chart_and_new_workbook(self):
        self.assertEqual(self.client.get("/api/new").status_code, 200)
        execute(self.book, Plan(actions=[
            Action(op="sort", sheet="Sales", target="A1:C4", column=2, descending=True),
            Action(op="summary", sheet="Sales", target="A1:C4", metric_column=2),
            Action(op="chart", sheet="Summary", target="A1:B3"),
        ]))
        self.assertEqual(self.sheet["B2"].value, 7)
        self.assertEqual(self.book["Summary"]["B3"].value, 8)
        self.assertIn("Summary", load_workbook(io.BytesIO(export(self.book))).sheetnames)

    def test_csv_formula_like_text(self):
        file = ("input.csv", b"Name,Value\nRow,=5+5\n")
        preview = self.post("preview", {"instruction": "bold A1:B1"}, file).json()
        result = self.post("export", {"tool_plan": json.dumps(preview["plan"]),
                                      "token": preview["token"], "confirmed": True}, file)
        cell = load_workbook(io.BytesIO(result.content)).active["B2"]
        self.assertEqual(cell.data_type, "s")
        self.assertEqual(cell.value, "=5+5")

    def test_invalid_files_targets_and_formulas(self):
        for name, data in [("text.txt", b"x"), ("bad.xlsx", b"bad")]:
            self.assertEqual(self.post("inspect", {}, (name, data)).status_code, 422)
        for instruction in ["fill B2 with =WEBSERVICE(A1)", "fill XFE1 with =A1",
                            "fill A2 with =#REF!", "fill C3:C2 with =A1"]:
            with self.subTest(instruction=instruction):
                self.assertEqual(self.post("preview", {"instruction": instruction}).status_code, 422)


if __name__ == "__main__":
    unittest.main()
