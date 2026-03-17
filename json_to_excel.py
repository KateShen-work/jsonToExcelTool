#!/usr/bin/env python3
"""
Convert a JSON file (with a "Data" array of objects) to an Excel workbook.

Usage:
  python json_to_excel.py
    With no arguments, converts every .json in the project root to .xlsx in the same folder.

  python json_to_excel.py <input.json> [output.xlsx]
    If output is omitted, writes to <input_basename>.xlsx next to the input file.
"""

import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# Manual column keys: set to a non-empty list to fix column order and selection.
# Only these keys are written, in this order; missing keys in a row become empty cells.
# Leave empty [] to auto-detect columns from the data.
# Example: KEYS = ["id", "name", "status"]
KEYS: list[str] = ["data", "orderable"]


def _ordered_keys(rows: list) -> list[str]:
    """Return column keys in order of first appearance across all row dicts."""
    seen = {}
    for row in rows:
        if not isinstance(row, dict):
            continue
        for k in row:
            if k not in seen:
                seen[k] = len(seen)
    return sorted(seen, key=seen.__getitem__)


def _resolve_keys(rows: list) -> list[str]:
    """Use KEYS if set, otherwise infer from data."""
    if KEYS:
        return KEYS
    return _ordered_keys(rows)


def _cell_value(value) -> str | int | float | None:
    """Flatten value for a cell: serialize dict/list to JSON string."""
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def convert_file(input_path: Path, output_path: Path) -> int:
    """Load JSON from input_path, build workbook, save to output_path. Returns row count. Raises on error."""
    if not input_path.exists():
        raise FileNotFoundError(f"file not found: {input_path}")

    with open(input_path, "r") as f:
        data = json.load(f)

    rows = data.get("Data", data) if isinstance(data, dict) else data
    if not isinstance(rows, list):
        raise ValueError("JSON must contain a 'Data' array or be an array of objects")

    keys = _resolve_keys(rows)
    if not keys:
        raise ValueError("No columns: set KEYS in the script or use JSON with object rows")

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col_idx, key in enumerate(keys, 1):
        cell = ws.cell(row=1, column=col_idx, value=key)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    success_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    error_fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
    num_cols = len(keys)

    for row_idx, row_data in enumerate(rows, 2):
        if not isinstance(row_data, dict):
            continue
        status_val = str(row_data.get("status", "")) if "status" in row_data else ""
        is_error = status_val.startswith("error")
        is_success = status_val.startswith("success")
        for col_idx, key in enumerate(keys, 1):
            value = _cell_value(row_data.get(key))
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if is_error:
                cell.fill = error_fill
            elif is_success:
                cell.fill = success_fill

    default_width = 15
    for col_idx in range(1, num_cols + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = default_width

    last_cell = get_column_letter(num_cols) + str(len(rows) + 1)
    ws.auto_filter.ref = f"A1:{last_cell}"
    ws.freeze_panes = "A2"

    wb.save(output_path)
    return len(rows)


def main():
    if len(sys.argv) >= 2:
        # Single-file mode
        input_path = Path(sys.argv[1])
        output_path = Path(sys.argv[2]) if len(sys.argv) >= 3 else input_path.with_suffix(".xlsx")
        try:
            n = convert_file(input_path, output_path)
            print(f"Wrote {n} rows to {output_path}")
        except (FileNotFoundError, ValueError, json.JSONDecodeError) as e:
            print(f"Error: {e}")
            sys.exit(1)
        return

    # No arguments: convert all JSON in project root
    root = Path(__file__).resolve().parent
    json_files = sorted(root.glob("*.json"))
    if not json_files:
        print("No JSON files found in project root.")
        return

    failed = False
    converted = []
    for input_path in json_files:
        output_path = input_path.with_suffix(".xlsx")
        try:
            n = convert_file(input_path, output_path)
            converted.append((input_path.name, output_path.name, n))
        except (FileNotFoundError, ValueError, json.JSONDecodeError) as e:
            print(f"Error converting {input_path.name}: {e}")
            failed = True

    if converted:
        parts = [f"{iname} -> {oname} ({n} rows)" for iname, oname, n in converted]
        print(f"Converted {len(converted)} file(s): {', '.join(parts)}")
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
