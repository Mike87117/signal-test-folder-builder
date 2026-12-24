import io
import unittest

from openpyxl import load_workbook

from xlsx_export import build_workbook


class BuildWorkbookTest(unittest.TestCase):
    def setUp(self):
        slot = ("", "LAN", "", "", "", "PCIE1")
        buffer = io.BytesIO()
        build_workbook([slot + ("GEN6", "RLM"), slot + ("GEN6", "SQ"), slot + ("", "RX")]).save(buffer)
        self.workbook = load_workbook(buffer)
        self.matrix = self.workbook["Test Matrix"]

    def test_matrix(self):
        rows = list(self.matrix.iter_rows(values_only=True))
        self.assertEqual(rows[0][5:9], ("Slot", "GEN", "Test Item", "Result"))
        self.assertEqual([row[7] for row in rows[1:]], ["RLM", "SQ", "RX"])

    def test_result_column_rules(self):
        self.assertEqual(self.matrix["I1"].value, "Result")
        self.assertEqual(str(self.matrix.data_validations.dataValidation[0].sqref), "I2:I4")
        self.assertEqual([str(rule.sqref) for rule in self.matrix.conditional_formatting], ["I2:I4"])

    def test_summary(self):
        summary = dict(self.workbook["Summary"].iter_rows(values_only=True))
        self.assertEqual(summary["Total Cases"], 3)
        for result in ("PASS", "FAIL", "NA", "BLOCK"):
            self.assertEqual(summary[f"{result} Count"], f"=COUNTIF('Test Matrix'!I:I,\"{result}\")")
        self.assertEqual(summary["Untested Count"], "=B1-SUM(B2:B5)")


if __name__ == "__main__":
    unittest.main()
