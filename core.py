"""資料夾命名、測試組合與設定檔的共用規則（不依賴 GUI）。"""

import re
from itertools import product

INVALID_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
WINDOWS_RESERVED_NAME = re.compile(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?", re.IGNORECASE)


def sanitize_name(name):
    if not name:
        return ""
    clean = INVALID_CHARS.sub("_", name).strip()
    # "." / ".." 會指向目前或上層目錄，不能直接當資料夾名稱
    if clean and not clean.strip(". "):
        return "_" * len(clean)
    # Windows 會自動移除結尾的句點與空白，先移除以免名稱與實際資料夾不一致
    clean = clean.rstrip(". ")
    if WINDOWS_RESERVED_NAME.fullmatch(clean):
        return f"_{clean}"
    return clean


def parse_multiline(text):
    values = []
    for token in re.split(r"[\n,;、]+", text):
        clean = sanitize_name(token.strip())
        if clean and clean not in values:
            values.append(clean)
    return values


def parse_number_list(text, label):
    """解析 `1,3-5,8` 這類編號，回傳排序後不重複的整數；空白回傳空清單。"""
    if not text.strip():
        return []
    if re.search(r"[^0-9,\-;、\s]", text):
        raise ValueError(f"{label}只允許數字、逗號、分號、頓號、換行、dash")

    numbers = set()
    for raw in re.split(r"[,;、\n]+", text):
        token = raw.strip()
        if not token:
            continue
        if "-" in token:
            m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", token)
            if not m:
                raise ValueError(f"{label}範圍格式錯誤：{token}")
            start, end = int(m.group(1)), int(m.group(2))
            if end < start:
                raise ValueError(f"{label}範圍不可反向：{token}")
            numbers.update(range(start, end + 1))
        else:
            if not token.isdigit():
                raise ValueError(f"{label}格式錯誤：{token}")
            numbers.add(int(token))
    if not numbers:
        raise ValueError(f"{label}解析後不可為空")
    return sorted(numbers)


def new_group():
    return {
        "card": "",
        "vendors": [],
        "cables": [],
        "connectors": [],
        "slot_prefix": "",
        "slot_list": "",
        "gen_list": "",
    }


def group_display_label(group, index):
    card = sanitize_name(group.get("card", ""))
    slot_prefix = sanitize_name(group.get("slot_prefix", ""))
    if card:
        return card
    if slot_prefix:
        return f"Slot: {slot_prefix}"
    return f"未命名設定 {index + 1}"


def slot_name(slot_prefix, number):
    joiner = "_" if slot_prefix and slot_prefix[-1].isdigit() else ""
    return sanitize_name(f"{slot_prefix}{joiner}{number}")


def validate_groups(groups):
    """回傳 (有效設定, 錯誤訊息)。完全空白的設定會略過。"""
    valid = []
    errors = []
    for idx, group in enumerate(groups):
        display_name = group_display_label(group, idx)
        slot_prefix = sanitize_name(group.get("slot_prefix", ""))
        if not slot_prefix:
            if any(group.values()):
                errors.append(f"{display_name}: Slot 名稱必填")
            continue

        numbers = {}
        for key, label in (("slot_list", "Slot 編號"), ("gen_list", "GEN 編號")):
            try:
                numbers[key] = parse_number_list(group.get(key, ""), label)
            except ValueError as ve:
                errors.append(f"{display_name}: {ve if '反向' in str(ve) else label + '格式錯誤'}")
                break
        else:
            valid.append(
                {
                    "index": idx,
                    "card": sanitize_name(group.get("card", "")),
                    "vendors": list(group.get("vendors", [])),
                    "cables": list(group.get("cables", [])),
                    "connectors": list(group.get("connectors", [])),
                    "slot_prefix": slot_prefix,
                    "slot_numbers": numbers["slot_list"],
                    "slot_names": [slot_name(slot_prefix, n) for n in numbers["slot_list"]] or [slot_prefix],
                    "gen_numbers": numbers["gen_list"],
                }
            )
    return valid, errors


def slot_leaves(gen_numbers):
    """每個 Slot 底下的測試項目，以 (GEN, 測試項目) 表示。"""
    leaves = []
    for g in gen_numbers:
        if g == 6:
            leaves.extend([("GEN6", "RLM"), ("GEN6", "SQ")])
        else:
            leaves.append((f"GEN{g}", ""))
    leaves.append(("", "RX"))
    return leaves


def iter_slots(mainboard_vendors, cfg):
    """逐一產生 (主板板廠, 小卡, 小卡板廠, Cable, Connector, Slot)，未填的項目為空字串。"""
    return product(
        mainboard_vendors or [""],
        [cfg["card"]],
        cfg["vendors"] or [""],
        cfg["cables"] or [""],
        cfg["connectors"] or [""],
        cfg["slot_names"],
    )


def matrix_rows(mainboard_vendors, valid_groups):
    """每個最底層資料夾對應一筆 (主板板廠, ..., Slot, GEN, 測試項目)。"""
    return [
        slot + leaf
        for cfg in valid_groups
        for slot in iter_slots(mainboard_vendors, cfg)
        for leaf in slot_leaves(cfg["gen_numbers"])
    ]


def folder_parts(row):
    """把 matrix_rows 的一筆資料轉成資料夾階層。"""
    return [part for part in row if part]


def count_folders(mainboard_vendors, valid_groups):
    """回傳 (Slot 資料夾數, GEN 資料夾數)。"""
    slot_total = 0
    gen_total = 0
    for cfg in valid_groups:
        slots = len(cfg["slot_names"])
        for values in (mainboard_vendors, cfg["vendors"], cfg["cables"], cfg["connectors"]):
            slots *= len(values) or 1
        slot_total += slots
        gen_total += slots * len(cfg["gen_numbers"])
    return slot_total, gen_total


def _clean_list(values):
    return [name for name in (sanitize_name(str(v)) for v in values) if name]


def _number_list_from_json(group, key):
    text = str(group.get(f"{key}_list", "")).strip()
    if text:
        return text
    # 舊版設定檔使用 *_start / *_end
    start = str(group.get(f"{key}_start", "")).strip()
    end = str(group.get(f"{key}_end", "")).strip()
    return f"{start}-{end}" if start and end else ""


def normalize_config(data):
    """清理設定檔內容；匯入與匯出共用，並支援舊版欄位。"""
    return {
        "dut": sanitize_name(str(data.get("dut", ""))),
        "version": sanitize_name(str(data.get("version", ""))),
        "output_path": str(data.get("output_path", "")).strip(),
        "mainboard_vendors": _clean_list(data.get("mainboard_vendors", [])),
        "groups": [
            {
                "card": sanitize_name(str(g.get("card", ""))),
                "vendors": _clean_list(g.get("vendors", [])),
                "cables": _clean_list(g.get("cables", [])),
                "connectors": _clean_list(g.get("connectors", [])),
                "slot_prefix": sanitize_name(str(g.get("slot_prefix", ""))),
                "slot_list": _number_list_from_json(g, "slot"),
                "gen_list": _number_list_from_json(g, "gen"),
            }
            for g in data.get("groups", [])
        ],
    }
