import json
import os
import re
import sys
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QProgressDialog,
    QPushButton,
    QSplitter,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

import core
from xlsx_export import build_workbook


class CreateFolderApp(QWidget):
    PATH_PLACEHOLDER = "尚未選擇路徑"

    def __init__(self):
        super().__init__()
        self.groups = []
        self.current_group_index = None
        self._loading_group = False
        self.preview_compact_mode = True
        self.init_ui()
        self.add_group()

    def init_ui(self):
        self.setWindowTitle("資料夾建立工具 v4.5")
        self.resize(1450, 900)

        self.setStyleSheet(
            """
            QWidget { background-color: #1e1e1e; color: #dcdcdc; font-size: 14px; }
            QLabel { color: #569cd6; font-weight: bold; }
            QLineEdit, QPlainTextEdit, QListWidget { background-color: #3c3c3c; border: 1px solid #555; color: white; padding: 5px; }
            QPushButton { background-color: #333; border: 1px solid #555; padding: 8px; min-width: 80px; }
            QPushButton:hover { background-color: #444; border-color: #0078d7; }
            QGroupBox { border: 1px solid #555; margin-top: 10px; padding-top: 8px; }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 3px; color: #9cdcfe; }
            """
        )

        main_layout = QVBoxLayout(self)

        top_nav = QHBoxLayout()
        path_group = QVBoxLayout()
        self.btn_select = QPushButton("選擇輸出路徑")
        self.lbl_path = QLabel(self.PATH_PLACEHOLDER)
        self.lbl_path.setStyleSheet("background: #073642; color: #268bd2; padding: 8px; border-radius: 4px;")
        path_group.addWidget(self.btn_select)
        path_group.addWidget(self.lbl_path)

        param_grid = QGridLayout()
        param_grid.addWidget(QLabel("DUT Name:"), 0, 0)
        self.edit_dut = QLineEdit()
        param_grid.addWidget(self.edit_dut, 0, 1)
        param_grid.addWidget(QLabel("Version:"), 1, 0)
        self.edit_ver = QLineEdit()
        param_grid.addWidget(self.edit_ver, 1, 1)
        param_grid.addWidget(QLabel("主板板廠清單"), 2, 0)
        self.txt_mainboard_vendors = QPlainTextEdit()
        self.txt_mainboard_vendors.setPlaceholderText("每行一個主板板廠")
        self.txt_mainboard_vendors.setFixedHeight(90)
        param_grid.addWidget(self.txt_mainboard_vendors, 2, 1)

        top_nav.addLayout(path_group, 3)
        top_nav.addSpacing(20)
        top_nav.addLayout(param_grid, 2)
        main_layout.addLayout(top_nav)

        toolbar = QHBoxLayout()
        self.btn_import_json = QPushButton("匯入 JSON")
        self.btn_export_json = QPushButton("匯出 JSON")
        self.btn_export_xlsx = QPushButton("匯出測試清單 XLSX")
        toolbar.addWidget(self.btn_import_json)
        toolbar.addWidget(self.btn_export_json)
        toolbar.addWidget(self.btn_export_xlsx)
        toolbar.addStretch()
        main_layout.addLayout(toolbar)

        center_splitter = QSplitter(Qt.Horizontal)

        left_box = QGroupBox("設定列表")
        left_layout = QVBoxLayout(left_box)
        self.list_groups = QListWidget()
        left_layout.addWidget(self.list_groups)

        left_btns_row1 = QHBoxLayout()
        left_btns_row2 = QHBoxLayout()
        self.btn_add_group = QPushButton("新增設定")
        self.btn_copy_group = QPushButton("複製設定")
        self.btn_del_group = QPushButton("刪除設定")
        self.btn_clear_current_group = QPushButton("清空目前設定")
        self.btn_clear_all_groups = QPushButton("清空全部設定")
        left_btns_row1.addWidget(self.btn_add_group)
        left_btns_row1.addWidget(self.btn_copy_group)
        left_btns_row1.addWidget(self.btn_del_group)
        left_btns_row2.addWidget(self.btn_clear_current_group)
        left_btns_row2.addWidget(self.btn_clear_all_groups)
        left_layout.addLayout(left_btns_row1)
        left_layout.addLayout(left_btns_row2)

        setting_box = QGroupBox("設定內容")
        form = QFormLayout(setting_box)

        self.edit_card = QLineEdit()
        self.txt_vendors = QPlainTextEdit()
        self.txt_cables = QPlainTextEdit()
        self.txt_connectors = QPlainTextEdit()
        self.edit_slot_prefix = QLineEdit()
        self.edit_slot_list = QLineEdit()
        self.edit_gen_list = QLineEdit()
        self.edit_slot_list.setPlaceholderText("可空白，例如 1-5 或 2,4")
        self.edit_gen_list.setPlaceholderText("可空白，例如 2,4 或 1,3-5,8")

        self.txt_vendors.setPlaceholderText("每行一個小卡板廠")
        self.txt_cables.setPlaceholderText("每行一個 Cable")
        self.txt_connectors.setPlaceholderText("每行一個 Connector")
        self.txt_vendors.setFixedHeight(80)
        self.txt_cables.setFixedHeight(80)
        self.txt_connectors.setFixedHeight(80)

        form.addRow("小卡名稱（可空白）", self.edit_card)
        form.addRow("小卡板廠清單", self.txt_vendors)
        form.addRow("Cable廠商清單", self.txt_cables)
        form.addRow("主板Connector名稱", self.txt_connectors)
        form.addRow("(小卡)Slot 名稱", self.edit_slot_prefix)
        form.addRow("Slot 編號", self.edit_slot_list)
        form.addRow("GEN 編號", self.edit_gen_list)
        self.lbl_number_rule_hint = QLabel(
            "編號規則說明（適用於 Slot / GEN）：\n"
            "1-5 代表連續範圍：1,2,3,4,5\n"
            "1,5 代表只建立 1 和 5\n"
            "1,3-5,8 代表：1,3,4,5,8\n"
            "GEN 編號可空白，空白時不建立 GEN 資料夾"
        )
        self.lbl_number_rule_hint.setWordWrap(True)
        self.lbl_number_rule_hint.setStyleSheet("color: #888; font-size: 12px; padding-left: 4px;")
        form.addRow("", self.lbl_number_rule_hint)

        preview_box = QGroupBox("資料夾結構預覽")
        preview_layout = QVBoxLayout(preview_box)
        self.lbl_preview_stats = QLabel("預估建立：Slot 資料夾 0 個，GEN 資料夾 0 個")
        self.lbl_preview_mode = QLabel("目前模式：精簡模式")
        self.lbl_preview_warning = QLabel("")
        self.lbl_preview_warning.setStyleSheet("color: #d19a66;")
        preview_layout.addWidget(self.lbl_preview_stats)
        preview_layout.addWidget(self.lbl_preview_mode)
        preview_layout.addWidget(self.lbl_preview_warning)
        preview_btns = QHBoxLayout()
        self.btn_expand_all = QPushButton("詳細模式")
        self.btn_collapse_all = QPushButton("精簡模式")
        self.btn_collapse_all.setEnabled(False)
        preview_btns.addWidget(self.btn_expand_all)
        preview_btns.addWidget(self.btn_collapse_all)
        preview_btns.addStretch()
        preview_layout.addLayout(preview_btns)
        self.preview_tree = QTreeWidget()
        self.preview_tree.setHeaderHidden(True)
        preview_layout.addWidget(self.preview_tree)

        center_splitter.addWidget(left_box)
        center_splitter.addWidget(setting_box)
        center_splitter.addWidget(preview_box)
        center_splitter.setSizes([280, 520, 650])
        center_splitter.setStretchFactor(0, 0)
        center_splitter.setStretchFactor(1, 1)
        center_splitter.setStretchFactor(2, 2)
        main_layout.addWidget(center_splitter, 1)

        bottom_row = QHBoxLayout()
        self.btn_confirm = QPushButton("開始建立資料夾")
        self.btn_confirm.setFixedHeight(45)
        self.btn_confirm.setStyleSheet("background-color: #0e639c; font-size: 16px; font-weight: bold;")
        bottom_row.addStretch()
        bottom_row.addWidget(self.btn_confirm, 1)
        main_layout.addLayout(bottom_row)

        self.btn_select.clicked.connect(self.select_directory)
        self.btn_import_json.clicked.connect(self.import_json)
        self.btn_export_json.clicked.connect(self.export_json)
        self.btn_export_xlsx.clicked.connect(self.export_test_list_xlsx)
        self.btn_confirm.clicked.connect(self.process_data)

        self.btn_add_group.clicked.connect(self.add_group)
        self.btn_copy_group.clicked.connect(self.copy_group)
        self.btn_del_group.clicked.connect(self.delete_group)
        self.btn_clear_current_group.clicked.connect(self.clear_current_group)
        self.btn_clear_all_groups.clicked.connect(self.clear_all_groups)
        self.list_groups.currentRowChanged.connect(self.on_group_selected)

        self.edit_dut.textChanged.connect(self.update_preview)
        self.edit_ver.textChanged.connect(self.update_preview)

        self.edit_card.textChanged.connect(self.save_current_group)
        self.edit_slot_prefix.textChanged.connect(self.save_current_group)
        self.edit_slot_list.textChanged.connect(self.save_current_group)
        self.edit_gen_list.textChanged.connect(self.save_current_group)
        self.txt_vendors.textChanged.connect(self.save_current_group)
        self.txt_cables.textChanged.connect(self.save_current_group)
        self.txt_connectors.textChanged.connect(self.save_current_group)
        self.txt_mainboard_vendors.textChanged.connect(self.update_preview)
        self.btn_expand_all.clicked.connect(self._set_detailed_preview)
        self.btn_collapse_all.clicked.connect(self._set_compact_preview)

    def _refresh_group_list(self):
        self.list_groups.blockSignals(True)
        self.list_groups.clear()
        for i, g in enumerate(self.groups):
            label = core.group_display_label(g, i)
            self.list_groups.addItem(QListWidgetItem(label))
        self.list_groups.blockSignals(False)

    def _update_group_list_label(self, idx):
        if idx is None or idx < 0 or idx >= len(self.groups):
            return
        item = self.list_groups.item(idx)
        if not item:
            return
        g = self.groups[idx]
        label = core.group_display_label(g, idx)
        item.setText(label)

    def add_group(self):
        self.save_current_group()
        self.groups.append(core.new_group())
        self._refresh_group_list()
        self.list_groups.setCurrentRow(len(self.groups) - 1)

    def copy_group(self):
        if self.current_group_index is None or self.current_group_index < 0:
            return
        self.save_current_group()
        src = self.groups[self.current_group_index]
        copied = {
            "card": src.get("card", ""),
            "vendors": list(src.get("vendors", [])),
            "cables": list(src.get("cables", [])),
            "connectors": list(src.get("connectors", [])),
            "slot_prefix": src.get("slot_prefix", ""),
            "slot_list": src.get("slot_list", ""),
            "gen_list": src.get("gen_list", ""),
        }
        self.groups.append(copied)
        self._refresh_group_list()
        self.list_groups.setCurrentRow(len(self.groups) - 1)

    def delete_group(self):
        if self.current_group_index is None or self.current_group_index < 0:
            return
        reply = QMessageBox.question(self, "確認", "確定要刪除目前設定嗎？")
        if reply != QMessageBox.StandardButton.Yes:
            return
        del self.groups[self.current_group_index]
        if not self.groups:
            self.groups.append(core.new_group())
        self._refresh_group_list()
        self.list_groups.setCurrentRow(min(self.current_group_index, len(self.groups) - 1))

    def clear_current_group(self):
        if self.current_group_index is None or self.current_group_index < 0 or self.current_group_index >= len(self.groups):
            return
        reply = QMessageBox.question(self, "確認", "確定要清空目前設定嗎？")
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.groups[self.current_group_index] = core.new_group()
        self.load_current_group()
        self._update_group_list_label(self.current_group_index)
        self.update_preview()

    def clear_all_groups(self):
        reply = QMessageBox.question(self, "確認", "確定要清空全部設定嗎？")
        if reply != QMessageBox.StandardButton.Yes:
            return
        self.groups = [core.new_group()]
        self._refresh_group_list()
        self.list_groups.setCurrentRow(0)
        self.update_preview()

    def on_group_selected(self, row):
        self.current_group_index = row
        self.load_current_group()

    def load_current_group(self):
        if self.current_group_index is None or self.current_group_index < 0 or self.current_group_index >= len(self.groups):
            return

        g = self.groups[self.current_group_index]
        self._loading_group = True
        self.edit_card.setText(g.get("card", ""))
        self.txt_vendors.setPlainText("\n".join(g.get("vendors", [])))
        self.txt_cables.setPlainText("\n".join(g.get("cables", [])))
        self.txt_connectors.setPlainText("\n".join(g.get("connectors", [])))
        self.edit_slot_prefix.setText(g.get("slot_prefix", ""))
        self.edit_slot_list.setText(g.get("slot_list", ""))
        self.edit_gen_list.setText(g.get("gen_list", ""))
        self._loading_group = False
        self.update_preview()

    def save_current_group(self):
        if self._loading_group:
            return
        if self.current_group_index is None or self.current_group_index < 0 or self.current_group_index >= len(self.groups):
            return

        g = self.groups[self.current_group_index]
        g["card"] = core.sanitize_name(self.edit_card.text().strip())
        g["vendors"] = core.parse_multiline(self.txt_vendors.toPlainText())
        g["cables"] = core.parse_multiline(self.txt_cables.toPlainText())
        g["connectors"] = core.parse_multiline(self.txt_connectors.toPlainText())
        g["slot_prefix"] = core.sanitize_name(self.edit_slot_prefix.text().strip())
        g["slot_list"] = self.edit_slot_list.text().strip()
        g["gen_list"] = self.edit_gen_list.text().strip()

        self._update_group_list_label(self.current_group_index)
        self.update_preview()

    def _looks_like_numbered_slot(self, slot_prefix):
        return slot_prefix.upper() in ["PCIE", "M2", "SLOT"]

    def _confirm_blank_slot_numbers(self, groups, action_name):
        warnings = []
        for cfg in groups:
            if not cfg["slot_numbers"] and self._looks_like_numbered_slot(cfg["slot_prefix"]):
                warnings.append(f"- {core.group_display_label(self.groups[cfg['index']], cfg['index'])}: Slot: {cfg['slot_prefix']}")
        if not warnings:
            return True
        msg = (
            "以下設定 Slot 編號空白，將直接建立固定名稱資料夾：\n"
            + "\n".join(warnings[:10])
            + f"\n是否繼續{action_name}？"
        )
        reply = QMessageBox.question(self, "確認", msg)
        return reply == QMessageBox.StandardButton.Yes

    def _ensure_child(self, parent_item, text):
        for i in range(parent_item.childCount()):
            child = parent_item.child(i)
            if child.text(0) == text:
                return child
        child = QTreeWidgetItem([text])
        parent_item.addChild(child)
        return child

    def _format_summary_values(self, label, values):
        if not values:
            return None
        count = len(values)
        max_samples = 3
        if count <= max_samples:
            sample_str = ", ".join(values)
        else:
            sample_str = ", ".join(values[:max_samples]) + f", +{count - max_samples}"
        return f"{label} ×{count} [{sample_str}]"

    def _add_dimension_summary(self, parent_item, label, values):
        text = self._format_summary_values(label, values)
        if text is None:
            return None
        item = self._ensure_child(parent_item, text)
        item.setToolTip(0, "\n".join(values))
        return item

    def _build_gen_summary(self, parent_item, gen_numbers):
        if gen_numbers:
            runs = []
            current_run = []
            for g in gen_numbers:
                if g == 6:
                    if current_run:
                        runs.append(current_run)
                        current_run = []
                    runs.append([6])
                else:
                    if not current_run:
                        current_run.append(g)
                    else:
                        if g == current_run[-1] + 1:
                            current_run.append(g)
                        else:
                            runs.append(current_run)
                            current_run = [g]
            if current_run:
                runs.append(current_run)

            for run in runs:
                if len(run) >= 2:
                    label = f"GEN{run[0]} ~ GEN{run[-1]}"
                    self._ensure_child(parent_item, label)
                else:
                    g = run[0]
                    gen_item = self._ensure_child(parent_item, f"GEN{g}")
                    if g == 6:
                        self._ensure_child(gen_item, "RLM")
                        self._ensure_child(gen_item, "SQ")

        self._ensure_child(parent_item, "RX")

    def _build_slot_summary(self, parent_item, cfg):
        slot_prefix = cfg["slot_prefix"]
        slot_numbers = cfg["slot_numbers"]

        if not slot_numbers:
            name = cfg["slot_names"][0] if cfg["slot_names"] else slot_prefix
            slot_item = self._ensure_child(parent_item, name)
            self._build_gen_summary(slot_item, cfg["gen_numbers"])
            return

        runs = []
        current_run = []
        for n in slot_numbers:
            if not current_run:
                current_run.append(n)
            else:
                if n == current_run[-1] + 1:
                    current_run.append(n)
                else:
                    runs.append(current_run)
                    current_run = [n]
        if current_run:
            runs.append(current_run)

        for run in runs:
            if len(run) >= 2:
                label = f"{core.slot_name(slot_prefix, run[0])} ~ {core.slot_name(slot_prefix, run[-1])}"
            else:
                label = core.slot_name(slot_prefix, run[0])
            slot_item = self._ensure_child(parent_item, label)
            self._build_gen_summary(slot_item, cfg["gen_numbers"])

    def _build_summary_preview(self, base_item, preview_groups):
        mainboard_vendors = self._mainboard_vendors()

        for cfg in preview_groups:
            card = cfg["card"]
            if card:
                group_label = card
            else:
                group_label = core.group_display_label(self.groups[cfg["index"]], cfg["index"])

            group_item = QTreeWidgetItem([group_label])
            base_item.addChild(group_item)

            self._add_dimension_summary(group_item, "Mainboard Vendor", mainboard_vendors)
            self._add_dimension_summary(group_item, "Card Vendor", cfg["vendors"])
            self._add_dimension_summary(group_item, "Cable", cfg["cables"])
            self._add_dimension_summary(group_item, "Connector", cfg["connectors"])
            self._build_slot_summary(group_item, cfg)

    def _natural_key(self, text):
        if text == "RX":
            return (1, "RX", -1)
        m = re.match(r"^(.*?)(\d+)$", text or "")
        if not m:
            return (0, text or "", -1)
        return (0, m.group(1), int(m.group(2)))

    def _add_detailed_paths(self, root_item, paths):
        children_map = {}
        for path in paths:
            if not path:
                continue
            children_map.setdefault(path[0], []).append(path[1:])

        names = sorted(children_map.keys(), key=self._natural_key)
        for name in names:
            child = self._ensure_child(root_item, name)
            remain_paths = [p for p in children_map[name] if p]
            if remain_paths:
                self._add_detailed_paths(child, remain_paths)

    def _build_detailed_preview(self, base_item, preview_groups):
        rows = core.matrix_rows(self._mainboard_vendors(), preview_groups)
        self._add_detailed_paths(base_item, [core.folder_parts(row) for row in rows])

    def _mainboard_vendors(self):
        return core.parse_multiline(self.txt_mainboard_vendors.toPlainText())

    def _set_detailed_preview(self):
        self.preview_compact_mode = False
        self.lbl_preview_mode.setText("目前模式：詳細模式")
        self.btn_expand_all.setEnabled(False)
        self.btn_collapse_all.setEnabled(True)
        self.update_preview()

    def _set_compact_preview(self):
        self.preview_compact_mode = True
        self.lbl_preview_mode.setText("目前模式：精簡模式")
        self.btn_collapse_all.setEnabled(False)
        self.btn_expand_all.setEnabled(True)
        self.update_preview()

    def update_preview(self):
        self.preview_tree.clear()

        dut = core.sanitize_name(self.edit_dut.text().strip()) or "DUT"
        ver = core.sanitize_name(self.edit_ver.text().strip())

        root_item = QTreeWidgetItem([dut])
        self.preview_tree.addTopLevelItem(root_item)

        base_item = root_item
        if ver:
            base_item = self._ensure_child(root_item, ver)

        preview_groups, preview_errors = core.validate_groups(self.groups)

        if self.preview_compact_mode:
            self._build_summary_preview(base_item, preview_groups)
        else:
            self._build_detailed_preview(base_item, preview_groups)

        slot_total, gen_total = core.count_folders(self._mainboard_vendors(), preview_groups)
        self.lbl_preview_stats.setText(f"預估建立：Slot 資料夾 {slot_total:,} 個 ｜ GEN 資料夾 {gen_total:,} 個")
        if preview_errors:
            lines = "\n".join(f"- {e}" for e in preview_errors[:3])
            self.lbl_preview_warning.setText("Preview 警告：\n" + lines)
        else:
            self.lbl_preview_warning.setText("")
        self.preview_tree.expandAll()

    def select_directory(self):
        folder_path = QFileDialog.getExistingDirectory(self, "選擇輸出資料夾")
        if folder_path:
            self.lbl_path.setText(folder_path)

    def export_json(self):
        self.save_current_group()
        path, _ = QFileDialog.getSaveFileName(self, "匯出 JSON", "", "JSON Files (*.json)")
        if not path:
            return

        data = core.normalize_config(
            {
                "dut": self.edit_dut.text(),
                "version": self.edit_ver.text(),
                "output_path": "" if self.lbl_path.text() == self.PATH_PLACEHOLDER else self.lbl_path.text(),
                "mainboard_vendors": self._mainboard_vendors(),
                "groups": self.groups,
            }
        )

        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            QMessageBox.information(self, "完成", "JSON 匯出完成")
        except Exception as e:
            QMessageBox.critical(self, "錯誤", str(e))

    def import_json(self):
        path, _ = QFileDialog.getOpenFileName(self, "匯入 JSON", "", "JSON Files (*.json)")
        if not path:
            return

        try:
            # 全部解析成功才更新畫面，避免壞掉的設定檔清掉目前內容
            with open(path, "r", encoding="utf-8") as f:
                data = core.normalize_config(json.load(f))

            self.edit_dut.setText(data["dut"])
            self.edit_ver.setText(data["version"])
            self.lbl_path.setText(data["output_path"] or self.PATH_PLACEHOLDER)
            self.txt_mainboard_vendors.setPlainText("\n".join(data["mainboard_vendors"]))
            self.groups = data["groups"] or [core.new_group()]

            self._refresh_group_list()
            self.list_groups.setCurrentRow(0)
            self.update_preview()
            QMessageBox.information(self, "完成", "JSON 匯入完成")
        except Exception as e:
            QMessageBox.critical(self, "錯誤", str(e))

    def export_test_list_xlsx(self):
        self.save_current_group()
        path, _ = QFileDialog.getSaveFileName(self, "匯出測試清單 XLSX", "", "Excel Files (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"

        valid_groups, errors = core.validate_groups(self.groups)
        if errors:
            return QMessageBox.warning(self, "輸入有誤", "請先修正以下問題：\n" + "\n".join(errors[:10]))
        if not self._confirm_blank_slot_numbers(valid_groups, "匯出"):
            return

        rows = core.matrix_rows(self._mainboard_vendors(), valid_groups)
        if not rows:
            return QMessageBox.information(self, "提醒", "目前沒有可匯出的有效測試資料")

        try:
            build_workbook(rows).save(path)
            QMessageBox.information(self, "完成", "測試清單 XLSX 匯出完成")
        except Exception as e:
            QMessageBox.critical(self, "錯誤", str(e))

    def process_data(self):
        self.save_current_group()

        root = self.lbl_path.text().strip()
        dut = core.sanitize_name(self.edit_dut.text().strip())
        ver = core.sanitize_name(self.edit_ver.text().strip())

        if root == self.PATH_PLACEHOLDER or not dut:
            return QMessageBox.warning(self, "提醒", "請先選擇輸出路徑，並填寫 DUT Name")

        valid_groups, errors = core.validate_groups(self.groups)
        if errors:
            return QMessageBox.warning(self, "輸入有誤", "請先修正以下問題：\n" + "\n".join(errors[:10]))
        if not valid_groups:
            return QMessageBox.information(self, "提醒", "請至少填寫一個有效群組")
        if not self._confirm_blank_slot_numbers(valid_groups, "建立"):
            return

        base_path = Path(root) / dut
        if ver:
            base_path = base_path / ver

        mainboard_vendors = self._mainboard_vendors()
        total = len(core.matrix_rows(mainboard_vendors, valid_groups))
        progress = QProgressDialog("正在建立資料夾...", "取消", 0, max(1, total), self)
        progress.setWindowModality(Qt.WindowModal)

        try:
            step = 0
            for cfg in valid_groups:
                leaves = core.slot_leaves(cfg["gen_numbers"])
                for slot in core.iter_slots(mainboard_vendors, cfg):
                    if progress.wasCanceled():
                        break
                    for leaf in leaves:
                        base_path.joinpath(*core.folder_parts(slot + leaf)).mkdir(parents=True, exist_ok=True)
                        step += 1
                        progress.setValue(step)
                if progress.wasCanceled():
                    break

            if progress.wasCanceled():
                QMessageBox.information(self, "完成", "作業已取消（已建立部分資料夾）")
            else:
                reply = QMessageBox.question(
                    self,
                    "完成",
                    "資料夾建立完成，是否開啟 DUT 資料夾？"
                )
                if reply == QMessageBox.StandardButton.Yes:
                    open_path = Path(root) / dut
                    try:
                        os.startfile(str(open_path))
                    except Exception as open_err:
                        QMessageBox.warning(self, "提醒", f"無法開啟資料夾：{open_err}")
        except Exception as e:
            QMessageBox.critical(self, "錯誤", f"建立失敗: {e}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = CreateFolderApp()
    window.show()
    sys.exit(app.exec())
