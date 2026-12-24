import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from openpyxl import load_workbook
from PySide6.QtWidgets import QApplication, QMessageBox

import main


class MainWindowTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.output = self.root / "out"
        self.output.mkdir()
        # 對話框會卡住測試，全部換成 mock；question 一律回答 No，避免開啟檔案總管
        self.dialogs = {}
        for name in ("warning", "information", "critical", "question"):
            patcher = patch.object(QMessageBox, name, return_value=QMessageBox.StandardButton.No)
            self.dialogs[name] = patcher.start()
            self.addCleanup(patcher.stop)
        self.window = main.CreateFolderApp()
        self.addCleanup(self.window.deleteLater)
        self.window.lbl_path.setText(str(self.output))

    def fill(self):
        self.window.edit_dut.setText("..")
        self.window.txt_mainboard_vendors.setPlainText("M1\nM2")
        self.window.edit_card.setText("LAN")
        self.window.edit_slot_prefix.setText("PCIE")
        self.window.edit_slot_list.setText("1-2")
        self.window.edit_gen_list.setText("5,6")

    def test_missing_slot_name_creates_nothing(self):
        self.window.edit_dut.setText("DUT")
        self.window.edit_card.setText("LAN")
        self.assertIn("Slot 名稱必填", self.window.lbl_preview_warning.text())
        self.window.process_data()
        self.dialogs["warning"].assert_called_once()
        self.assertEqual(list(self.output.iterdir()), [])

    def test_folders_match_xlsx_and_stay_in_output(self):
        self.fill()
        self.window.process_data()
        xlsx = self.root / "list.xlsx"
        with patch.object(main.QFileDialog, "getSaveFileName", return_value=(str(xlsx), "")):
            self.window.export_test_list_xlsx()
        self.dialogs["critical"].assert_not_called()
        self.assertEqual({p.name for p in self.root.iterdir()}, {"out", "list.xlsx"})

        base = self.output / "__"
        folders = {p.relative_to(base).parts for p in base.rglob("*") if not any(p.iterdir())}
        rows = list(load_workbook(xlsx)["Test Matrix"].iter_rows(min_row=2, max_col=8, values_only=True))
        self.assertEqual(len(rows), 16)
        self.assertEqual({tuple(v for v in row if v) for row in rows}, folders)

    def test_json_round_trip(self):
        self.fill()
        path = self.root / "config.json"
        with patch.object(main.QFileDialog, "getSaveFileName", return_value=(str(path), "")):
            self.window.export_json()
        expected = json.loads(json.dumps(self.window.groups))
        self.window.groups = [main.core.new_group()]
        with patch.object(main.QFileDialog, "getOpenFileName", return_value=(str(path), "")):
            self.window.import_json()
        self.assertEqual(self.window.groups, expected)
        self.assertEqual(self.window.edit_card.text(), "LAN")

    def test_broken_json_keeps_current_settings(self):
        self.fill()
        before = json.dumps(self.window.groups)
        path = self.root / "broken.json"
        path.write_text('{"dut": "NEW", "groups": [1]}', encoding="utf-8")
        with patch.object(main.QFileDialog, "getOpenFileName", return_value=(str(path), "")):
            self.window.import_json()
        self.dialogs["critical"].assert_called_once()
        self.assertEqual(json.dumps(self.window.groups), before)
        self.assertEqual(self.window.edit_dut.text(), "..")


if __name__ == "__main__":
    unittest.main()
