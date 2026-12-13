"""Conservative terminal legend and blank-register classification."""
import tempfile
import unittest
from pathlib import Path

import xlsxwriter

from nmdc_profiler.coverage import audit_model
from nmdc_profiler.extractor import discover_layout, read_sheet_model


class StructuralCoverageTests(unittest.TestCase):
    def model(self, extra, project=False):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            path = root / "2701_register.xlsx"
            with xlsxwriter.Workbook(path) as workbook:
                sheet = workbook.add_worksheet("Register")
                sheet.write_row(0, 0, ["Sr. No."] + (["PROJECT"] if project else []) + [
                    "Document No.", "Document Title", "Revision", "Date", "Ref", "Status"])
                sheet.write_row(1, 0, [1] + ([2701] if project else []) + [
                    "2701-PR-001", "Test procedure", "01", "2026-01-02", "TR-01", "IFR"])
                for index, values in enumerate(extra, 2):
                    sheet.write_row(index, 0, values)
            model = read_sheet_model(path, root, "Register")
            layout, _ = discover_layout(model)
            self.assertIsNotNone(layout)
            return model, layout

    def structural(self, model, layout):
        result = audit_model(model, layout, [])
        return {x["row"]: x["reason"] for x in result["structural_evidence"]}

    def test_footer_requires_recognized_definitions_and_no_additional_evidence(self):
        lines = [["DOCUMENT CLASS : APPROVAL ; REVIEW ; INFORMATION ; AS-BUILT"],
                 ["ABC APPROVAL CODE : [A] APPROVED; [B] APPROVED WITH COMMENTS; "
                  "[C] REVISE & RE-SUBMIT; [D] REJECTED; [E] RETAINED FOR INFORMATION"]]
        model, layout = self.model(lines)
        self.assertEqual(self.structural(model, layout),
                         {3: "APPROVAL_CODE_LEGEND", 4: "APPROVAL_CODE_LEGEND"})
        model.cells[4, 1] += " Sent to client"
        self.assertEqual(self.structural(model, layout), {})
        for extra in ([lines[0], [lines[1][0], "", "Orphan title"]], lines + [["Follow-up"]]):
            self.assertEqual(self.structural(*self.model(extra)), {})

    def test_trailing_slots_require_contiguous_serial_and_matched_project(self):
        model, layout = self.model([[2, 2701], [3, 2701]], project=True)
        self.assertEqual(self.structural(model, layout),
                         {3: "SERIAL_PROJECT_EMPTY_SLOT", 4: "SERIAL_PROJECT_EMPTY_SLOT"})
        for changes in ({(3, 2): "2702"}, {(4, 1): "7"}, {(4, 4): "Unknown title"},
                        {(3, 5): "Rev A"}, {(1, 2): "Unknown"}, {(2, 3): "2702-PR-001"}):
            model, layout = self.model([[2, 2701], [3, 2701]], project=True)
            model.cells.update(changes)
            self.assertEqual(self.structural(model, layout), {})

    def test_increment_formula_requires_same_column_prior_value_and_no_other_evidence(self):
        model, layout = self.model([[2]])
        model.formulas[3, 1] = "A2+1"
        self.assertEqual(self.structural(model, layout), {3: "SERIAL_ONLY_EMPTY_REGISTER_ROW"})
        for formula in ("B2+1", "A3+1", "2", "A1+1", "A2+2"):
            model.formulas[3, 1] = formula
            self.assertEqual(self.structural(model, layout), {})
        model.formulas[3, 1] = "A2+1"
        model.cells[3, 1] = "3"
        self.assertEqual(self.structural(model, layout), {})
        model.cells[3, 1] = "2"
        model.formulas[3, 6] = "F2"
        self.assertEqual(self.structural(model, layout), {})
