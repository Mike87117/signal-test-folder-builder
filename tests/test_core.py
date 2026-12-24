import unittest

import core


def group(**values):
    return {**core.new_group(), **values}


class SanitizeNameTest(unittest.TestCase):
    def test_names(self):
        cases = {
            "": "",
            " LAN ": "LAN",
            "主板": "主板",
            'a/b:c*"d': "a_b_c__d",
            ".": "_",
            "..": "__",
            "a/..": "a_",
            "Rev1.": "Rev1",
            "Rev1.2": "Rev1.2",
            "CON": "_CON",
            "con.txt": "_con.txt",
            "COM1": "_COM1",
            "COM10": "COM10",
            "CONN": "CONN",
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(core.sanitize_name(raw), expected)
                self.assertEqual(core.sanitize_name(expected), expected)

    def test_multiline_splits_and_removes_duplicates(self):
        self.assertEqual(core.parse_multiline("A\nB, C;D、A\n\n"), ["A", "B", "C", "D"])


class ParseNumberListTest(unittest.TestCase):
    def test_valid(self):
        cases = {
            "": [],
            "  ": [],
            "1-5": [1, 2, 3, 4, 5],
            "1,5": [1, 5],
            "8、1;3 - 5\n4": [1, 3, 4, 5, 8],
            "3-3": [3],
        }
        for text, expected in cases.items():
            with self.subTest(text=text):
                self.assertEqual(core.parse_number_list(text, "Slot 編號"), expected)

    def test_invalid(self):
        for text in ("5-1", "a", "1-", "1-2-3", "1 2", ",", "1.5"):
            with self.subTest(text=text), self.assertRaises(ValueError):
                core.parse_number_list(text, "Slot 編號")


class ValidateGroupsTest(unittest.TestCase):
    def test_blank_group_is_ignored(self):
        self.assertEqual(core.validate_groups([core.new_group()]), ([], []))

    def test_any_value_requires_slot_name(self):
        values = {"card": "LAN", "vendors": ["V"], "cables": ["C"], "connectors": ["K"], "slot_list": "1", "gen_list": "5"}
        for key, value in values.items():
            with self.subTest(key=key):
                valid, errors = core.validate_groups([group(**{key: value})])
                self.assertEqual(valid, [])
                self.assertEqual(len(errors), 1)
                self.assertIn("Slot 名稱必填", errors[0])

    def test_number_errors(self):
        cases = [
            ({"slot_list": "5-1"}, "PCIE: Slot 編號範圍不可反向：5-1"),
            ({"slot_list": "x"}, "PCIE: Slot 編號格式錯誤"),
            ({"gen_list": "x"}, "PCIE: GEN 編號格式錯誤"),
        ]
        for values, message in cases:
            with self.subTest(values=values):
                _, errors = core.validate_groups([group(slot_prefix="PCIE", **values)])
                self.assertEqual(errors, [message.replace("PCIE", "Slot: PCIE")])

    def test_slot_names(self):
        cases = [("PCIE", "1-2", ["PCIE1", "PCIE2"]), ("M2", "1", ["M2_1"]), ("COM", "1", ["_COM1"]), ("OCP", "", ["OCP"])]
        for prefix, numbers, expected in cases:
            with self.subTest(prefix=prefix):
                valid, errors = core.validate_groups([group(slot_prefix=prefix, slot_list=numbers)])
                self.assertEqual(errors, [])
                self.assertEqual(valid[0]["slot_names"], expected)


class MatrixTest(unittest.TestCase):
    def test_rows_for_gen6_and_rx(self):
        valid, _ = core.validate_groups([group(card="LAN", slot_prefix="PCIE", slot_list="1", gen_list="5,6")])
        slot = ("", "LAN", "", "", "", "PCIE1")
        self.assertEqual(
            core.matrix_rows([], valid),
            [slot + ("GEN5", ""), slot + ("GEN6", "RLM"), slot + ("GEN6", "SQ"), slot + ("", "RX")],
        )
        self.assertEqual(core.folder_parts(slot + ("GEN6", "RLM")), ["LAN", "PCIE1", "GEN6", "RLM"])

    def test_combinations_and_counts(self):
        valid, _ = core.validate_groups(
            [
                group(vendors=["V1", "V2"], cables=["C1", "C2", "C3"], slot_prefix="PCIE", slot_list="1-2", gen_list="4-5"),
                group(slot_prefix="OCP"),
            ]
        )
        rows = core.matrix_rows(["M1", "M2"], valid)
        # 第一組 2*2*3*2 個 Slot，各有 GEN4、GEN5、RX；第二組 2 個 Slot，各有 RX
        self.assertEqual(len(rows), 24 * 3 + 2)
        self.assertEqual(len(set(rows)), len(rows))
        self.assertEqual(core.count_folders(["M1", "M2"], valid), (26, 48))


class NormalizeConfigTest(unittest.TestCase):
    def test_cleans_names_and_is_stable(self):
        config = core.normalize_config(
            {"dut": "..", "version": 1, "mainboard_vendors": ["A/B", ""], "groups": [{"card": "CON", "slot_prefix": "PCIE", "slot_list": "1-2"}]}
        )
        self.assertEqual((config["dut"], config["version"], config["mainboard_vendors"]), ("__", "1", ["A_B"]))
        self.assertEqual(config["groups"], [group(card="_CON", slot_prefix="PCIE", slot_list="1-2")])
        self.assertEqual(core.normalize_config(config), config)

    def test_legacy_start_end(self):
        config = core.normalize_config({"groups": [{"slot_prefix": "PCIE", "slot_start": 1, "slot_end": 4, "gen_start": 5}]})
        self.assertEqual(config["groups"][0]["slot_list"], "1-4")
        self.assertEqual(config["groups"][0]["gen_list"], "")


if __name__ == "__main__":
    unittest.main()
