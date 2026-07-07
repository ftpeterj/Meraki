#!/usr/bin/env python3
"""Ingest cable-run workbooks and emit a grouped CSV by cable color guideline."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# Ordered guideline groups: Trunk and Fiber intentionally last.
CABLE_COLOR_GUIDELINES: list[dict[str, str | int]] = [
    {"category": "AP Data", "color": "White", "sort_order": 1},
    {"category": "Security Device/Cameras", "color": "Purple", "sort_order": 2},
    {"category": "AV Equipment", "color": "Grey", "sort_order": 3},
    {"category": "Management", "color": "Yellow", "sort_order": 4},
    {"category": "Data Cable", "color": "Blue", "sort_order": 5},
    {"category": "Don't Punch Down", "color": "Green", "sort_order": 6},
    {"category": "Trunk", "color": "Red", "sort_order": 7},
    {"category": "Fiber", "color": "Black", "sort_order": 8},
]

GUIDELINE_BY_KEY = {
    re.sub(r"\s+", " ", g["category"].strip().lower()): g for g in CABLE_COLOR_GUIDELINES
}
GUIDELINE_BY_KEY.update(
    {
        "ap data": GUIDELINE_BY_KEY["ap data"],
        "av  equipment": GUIDELINE_BY_KEY["av equipment"],
        "data cable": GUIDELINE_BY_KEY["data cable"],
        "don’t punch down": GUIDELINE_BY_KEY["don't punch down"],
        "don't punch down": GUIDELINE_BY_KEY["don't punch down"],
    }
)

FIBER_CABLE_TYPES = {"MMF", "SMF", "FIBER", "OM3", "OM4", "OS2"}
OUTPUT_COLUMNS = [
    "sheet_name",
    "table_type",
    "cable_color_category",
    "cable_color",
    "category_sort_order",
    "source_device_model",
    "source_device_name",
    "source_label",
    "source_port",
    "notes",
    "dest_device_model",
    "dest_device_name",
    "dest_port",
    "PortType",
    "VLAN",
    "VLAN Allowed",
    "PoE",
    "RSTP",
    "Status",
    "cable_length",
    "cable_type",
    "excel_row",
]

CONFIG_COLUMNS = {
    "PortType": "",
    "VLAN": "",
    "VLAN Allowed": "",
    "PoE": "",
    "RSTP": "",
    "Status": "",
}


def normalize_key(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u2019", "'").strip().lower()
    return re.sub(r"\s+", " ", text)


def guideline_from_key(key: str) -> dict[str, str | int] | None:
    return GUIDELINE_BY_KEY.get(normalize_key(key))


def row_is_blank(ws, row_idx: int, max_col: int = 10) -> bool:
    return all(ws.cell(row_idx, col).value in (None, "") for col in range(1, max_col + 1))


def is_valid_cable_run(row: dict) -> bool:
    key_fields = (
        row["source_device_model"],
        row["source_device_name"],
        row["source_label"],
        row["notes"],
        row["dest_device_model"],
        row["dest_device_name"],
    )
    return any(value not in (None, "") for value in key_fields)


def detect_tables(ws) -> list[dict]:
    tables: list[dict] = []
    for row_idx in range(1, ws.max_row + 1):
        headers = [ws.cell(row_idx, col).value for col in range(1, 12)]
        joined = " ".join(str(v) for v in headers if v)

        if headers[0] == "Device Model" and "Cable Length" in joined and "AP Name/Notes" in joined:
            if headers[1] == "Device Name":
                tables.append({"type": "standard", "header_row": row_idx})
            elif headers[1] == "AP Name/Notes":
                tables.append({"type": "trunk_fiber", "header_row": row_idx})

        if headers[0] == "Cable" and headers[1] == "Building/Room":
            tables.append({"type": "power", "header_row": row_idx})

    return tables


def classify_standard_row(col_a: object, notes: object) -> dict[str, str | int]:
    explicit = guideline_from_key(col_a)
    if explicit:
        return explicit

    notes_text = str(notes or "").strip()
    notes_key = normalize_key(notes_text)

    if guideline_from_key(notes_text):
        return guideline_from_key(notes_text)

    if "don" in notes_key and "punch" in notes_key:
        return GUIDELINE_BY_KEY["don't punch down"]

    if "pc and voice" in notes_key:
        return GUIDELINE_BY_KEY["data cable"]

    if re.search(r"M934-MV\d+", notes_text, re.IGNORECASE):
        return GUIDELINE_BY_KEY["ap data"]

    if re.search(r"M932-MR", notes_text, re.IGNORECASE):
        return GUIDELINE_BY_KEY["management"]

    if any(token in notes_key for token in ("security", "camera", "cam ", "cctv")):
        return GUIDELINE_BY_KEY["security device/cameras"]

    if any(token in notes_key for token in (" av ", "audio", "video", "av equip")) or notes_text.upper().startswith("AV"):
        return GUIDELINE_BY_KEY["av equipment"]

    if any(token in notes_key for token in ("mgmt", "management", "oob", "console")):
        return GUIDELINE_BY_KEY["management"]

    return {
        "category": "Unclassified",
        "color": "",
        "sort_order": 99,
    }


def classify_trunk_fiber_row(notes: object, cable_type: object) -> dict[str, str | int]:
    cable_type_text = str(cable_type or "").strip().upper()
    if cable_type_text in FIBER_CABLE_TYPES:
        return GUIDELINE_BY_KEY["fiber"]

    notes_key = normalize_key(notes)
    if "fiber" in notes_key:
        return GUIDELINE_BY_KEY["fiber"]

    return GUIDELINE_BY_KEY["trunk"]


def parse_standard_table(ws, sheet_name: str, header_row: int) -> list[dict]:
    rows: list[dict] = []
    row_idx = header_row + 1
    blank_streak = 0
    while row_idx <= ws.max_row:
        if row_is_blank(ws, row_idx):
            blank_streak += 1
            if blank_streak >= 3:
                break
            row_idx += 1
            continue
        blank_streak = 0

        col_a = ws.cell(row_idx, 1).value
        if col_a in ("Source", "Device Model"):
            break

        notes = ws.cell(row_idx, 5).value
        guideline = classify_standard_row(col_a, notes)
        category_in_col_a = guideline_from_key(col_a) is not None

        candidate = {
            "record_type": "cable_run",
            "sheet_name": sheet_name,
            "table_type": "standard",
            "cable_color_category": guideline["category"],
            "cable_color": guideline["color"],
            "category_sort_order": guideline["sort_order"],
            "source_device_model": "" if category_in_col_a else col_a,
            "source_device_name": ws.cell(row_idx, 2).value,
            "source_label": ws.cell(row_idx, 3).value,
            "source_port": ws.cell(row_idx, 4).value,
            "notes": notes,
            "dest_device_model": ws.cell(row_idx, 6).value,
            "dest_device_name": ws.cell(row_idx, 7).value,
            "dest_port": ws.cell(row_idx, 8).value,
            **CONFIG_COLUMNS,
            "cable_length": ws.cell(row_idx, 9).value,
            "cable_type": "",
            "excel_row": row_idx,
        }
        if is_valid_cable_run(candidate):
            rows.append(candidate)
        row_idx += 1

    return rows


def parse_trunk_fiber_table(ws, sheet_name: str, header_row: int) -> list[dict]:
    rows: list[dict] = []
    row_idx = header_row + 1
    blank_streak = 0
    while row_idx <= ws.max_row:
        if row_is_blank(ws, row_idx):
            blank_streak += 1
            if blank_streak >= 3:
                break
            row_idx += 1
            continue
        blank_streak = 0

        col_a = ws.cell(row_idx, 1).value
        if col_a in ("Source", "Device Model"):
            break

        notes = ws.cell(row_idx, 2).value
        cable_type = ws.cell(row_idx, 9).value
        cable_length = ws.cell(row_idx, 10).value if ws.cell(header_row, 10).value == "Cable Length" else ""

        guideline = classify_trunk_fiber_row(notes, cable_type)
        candidate = {
            "record_type": "cable_run",
            "sheet_name": sheet_name,
            "table_type": "trunk_fiber",
            "cable_color_category": guideline["category"],
            "cable_color": guideline["color"],
            "category_sort_order": guideline["sort_order"],
            "source_device_model": col_a,
            "source_device_name": ws.cell(row_idx, 4).value,
            "source_label": ws.cell(row_idx, 3).value,
            "source_port": ws.cell(row_idx, 5).value,
            "notes": notes,
            "dest_device_model": ws.cell(row_idx, 6).value,
            "dest_device_name": ws.cell(row_idx, 7).value,
            "dest_port": ws.cell(row_idx, 8).value,
            **CONFIG_COLUMNS,
            "cable_length": cable_length,
            "cable_type": cable_type,
            "excel_row": row_idx,
        }
        if is_valid_cable_run(candidate):
            rows.append(candidate)
        row_idx += 1

    return rows


def parse_power_table(ws, sheet_name: str, header_row: int) -> list[dict]:
    rows: list[dict] = []
    row_idx = header_row + 1
    while row_idx <= ws.max_row:
        if row_is_blank(ws, row_idx, max_col=14):
            row_idx += 1
            continue

        cable = ws.cell(row_idx, 1).value
        if cable in (None, "Cable"):
            row_idx += 1
            continue

        candidate = {
            "record_type": "cable_run",
            "sheet_name": sheet_name,
            "table_type": "power",
            "cable_color_category": "Power",
            "cable_color": "",
            "category_sort_order": 100,
            "source_device_model": ws.cell(row_idx, 4).value,
            "source_device_name": ws.cell(row_idx, 5).value,
            "source_label": ws.cell(row_idx, 6).value,
            "source_port": ws.cell(row_idx, 7).value,
            "notes": f"{ws.cell(row_idx, 2).value or ''} / {ws.cell(row_idx, 3).value or ''}".strip(" /"),
            "dest_device_model": ws.cell(row_idx, 11).value,
            "dest_device_name": ws.cell(row_idx, 12).value,
            "dest_port": ws.cell(row_idx, 13).value,
            **CONFIG_COLUMNS,
            "cable_length": "",
            "cable_type": ws.cell(row_idx, 8).value,
            "excel_row": row_idx,
        }
        if is_valid_cable_run(candidate):
            rows.append(candidate)
        row_idx += 1

    return rows


def ingest_workbook(path: Path) -> list[dict]:
    wb = load_workbook(path, data_only=True)
    parsed_rows: list[dict] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for table in detect_tables(ws):
            if table["type"] == "standard":
                parsed_rows.extend(parse_standard_table(ws, sheet_name, table["header_row"]))
            elif table["type"] == "trunk_fiber":
                parsed_rows.extend(parse_trunk_fiber_table(ws, sheet_name, table["header_row"]))
            elif table["type"] == "power":
                parsed_rows.extend(parse_power_table(ws, sheet_name, table["header_row"]))

    return parsed_rows


def build_grouped_output(parsed_rows: list[dict]) -> pd.DataFrame:
    grouped_rows: list[dict] = []

    for guideline in CABLE_COLOR_GUIDELINES:
        category_rows = [
            row
            for row in parsed_rows
            if row["record_type"] == "cable_run"
            and row["cable_color_category"] == guideline["category"]
        ]
        category_rows.sort(key=lambda row: (row["sheet_name"], row["excel_row"]))
        grouped_rows.extend(category_rows)

    extras = [
        row
        for row in parsed_rows
        if row["record_type"] == "cable_run"
        and row["cable_color_category"] not in {g["category"] for g in CABLE_COLOR_GUIDELINES}
    ]
    if extras:
        extras.sort(key=lambda row: (row["category_sort_order"], row["sheet_name"], row["excel_row"]))
        grouped_rows.extend(extras)

    return pd.DataFrame(grouped_rows, columns=OUTPUT_COLUMNS)


def resolve_output_path(input_path: Path, output: str | None = None) -> Path:
    if output:
        return Path(output)

    directory = input_path.parent
    stem = input_path.stem
    candidate = directory / f"{stem}_output.csv"
    if not candidate.exists():
        return candidate

    counter = 2
    while True:
        candidate = directory / f"{stem}_output{counter}.csv"
        if not candidate.exists():
            return candidate
        counter += 1


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "input",
        nargs="?",
        default="M934_Fiber_Copper Cable Runs.xlsx",
        help="Input .xlsx workbook path",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="Output CSV path (default: {input}_output.csv, auto-incrementing if needed)",
    )
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Input file not found: {input_path}", file=sys.stderr)
        return 1

    parsed_rows = ingest_workbook(input_path)
    output_df = build_grouped_output(parsed_rows)
    output_path = resolve_output_path(input_path, args.output)
    output_df.to_csv(output_path, index=False)

    run_counts = output_df.groupby("cable_color_category").size().to_dict()
    print(f"Wrote {len(output_df)} rows to {output_path}")
    print("Cable runs by category:")
    for guideline in CABLE_COLOR_GUIDELINES:
        count = run_counts.get(guideline["category"], 0)
        print(f"  {guideline['category']} ({guideline['color']}): {count}")
    for category, count in sorted(run_counts.items()):
        if category not in {g["category"] for g in CABLE_COLOR_GUIDELINES}:
            print(f"  {category}: {count}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())