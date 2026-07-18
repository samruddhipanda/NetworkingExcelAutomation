#!/usr/bin/env python3
"""
Create MOP workbooks from PortStatus exports and the MOP template.

Usage:
    python3 create_mop.py                  # show input form, then process all *_PortStatus.xlsx files
    python3 create_mop.py --config mop_inputs.json   # use pre-filled config (no GUI)
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import traceback
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

TEMPLATE_NAME = "Old New Leaf Replacement MOP.xlsx"
PORT_STATUS_SUFFIX = "_PortStatus.xlsx"
MOP_SUFFIX = "_MOP.xlsx"

REQUIRED_PORT_STATUS_COLUMNS = [
    "Switch",
    "Port",
    "Name",
    "Status",
    "Interface Config - Trunk/Access Vlan",
    "Vlan of the MAC learnt",
    "Duplex",
    "Speed",
    "Type",
    "Port Channel",
    "MLAG",
    "MAC",
    "IP Address",
    "MAC Count",
    "Vlan Name",
    "Server SN",
    "Server Owner",
    "Port Status",
    "Comments",
]

PORT_MATRIX_COLUMNS = ["Switch", "Port", "Port Status"]

INPUT_FIELDS = [
    "Old VPC Primary Switch",
    "Old VPC Secondary Switch",
    "New Switch 1",
    "New Switch 2",
    "New VPC ID",
    "Old VPC Primary Switch mgmt IP",
    "Old VPC Secondary Switch mgmt IP",
    "Old VPC Primary Switch SN",
    "Old VPC Secondary Switch SN",
    "New Switch 1 mgmt IP",
    "New Switch 2 mgmt IP",
    "New Switch 1 SN",
    "New Switch 2 SN",
]


@dataclass
class ProcessResult:
    port_status_file: str
    mop_file: str | None
    success: bool
    error: str | None = None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Create MOP workbooks from PortStatus files.")
    parser.add_argument(
        "--config",
        type=Path,
        help="JSON file with user input values (skips GUI).",
    )
    parser.add_argument(
        "--folder",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="Folder containing template and PortStatus workbooks.",
    )
    return parser.parse_args()


def show_input_form(
    initial: dict[str, str] | None = None,
    port_status_file: str | None = None,
) -> dict[str, str]:
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    title = "MOP Replacement Inputs"
    if port_status_file:
        title = f"MOP Inputs - {port_status_file}"
    root.title(title)
    root.resizable(True, True)

    entries: dict[str, tk.Entry] = {}
    initial = initial or {}

    frame = ttk.Frame(root, padding=12)
    frame.grid(row=0, column=0, sticky="nsew")
    root.columnconfigure(0, weight=1)
    root.rowconfigure(0, weight=1)

    heading = "Enter replacement values for placeholder substitution:"
    if port_status_file:
        heading = f"Configure MOP for:\n{port_status_file}"
    ttk.Label(
        frame,
        text=heading,
        font=("Helvetica", 11, "bold"),
    ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

    for idx, field in enumerate(INPUT_FIELDS, start=1):
        ttk.Label(frame, text=field + ":").grid(row=idx, column=0, sticky="w", padx=(0, 8), pady=3)
        entry = ttk.Entry(frame, width=50)
        entry.grid(row=idx, column=1, sticky="ew", pady=3)
        if field in initial:
            entry.insert(0, initial[field])
        entries[field] = entry

    frame.columnconfigure(1, weight=1)
    result: dict[str, str] = {}

    def on_submit() -> None:
        missing = [field for field in INPUT_FIELDS if not entries[field].get().strip()]
        if missing:
            messagebox.showerror(
                "Missing values",
                "Please provide values for:\n- " + "\n- ".join(missing),
            )
            return
        for field in INPUT_FIELDS:
            result[field] = entries[field].get().strip()
        root.destroy()

    def on_cancel() -> None:
        root.destroy()

    button_frame = ttk.Frame(frame)
    button_frame.grid(row=len(INPUT_FIELDS) + 1, column=0, columnspan=2, pady=(12, 0))
    ttk.Button(button_frame, text="Create MOPs", command=on_submit).pack(side="left", padx=(0, 8))
    ttk.Button(button_frame, text="Cancel", command=on_cancel).pack(side="left")

    root.protocol("WM_DELETE_WINDOW", on_cancel)
    root.mainloop()

    if not result:
        raise SystemExit("Input cancelled by user.")
    return result


def load_user_inputs(
    config_path: Path | None,
    port_status_file: str | None = None,
) -> dict[str, str]:
    if config_path:
        data = json.loads(config_path.read_text(encoding="utf-8"))
        if "files" in data and port_status_file:
            file_inputs = data["files"].get(port_status_file)
            if not file_inputs:
                raise ValueError(f"Config has no entry for file: {port_status_file}")
            data = file_inputs
        missing = [field for field in INPUT_FIELDS if not str(data.get(field, "")).strip()]
        if missing:
            raise ValueError(f"Config is missing required fields: {', '.join(missing)}")
        return {field: str(data[field]).strip() for field in INPUT_FIELDS}
    return show_input_form(port_status_file=port_status_file)


def find_port_status_sheet(wb: openpyxl.Workbook) -> Worksheet:
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers = [ws.cell(1, col).value for col in range(1, ws.max_column + 1)]
        header_set = {h for h in headers if h}
        if all(col in header_set for col in REQUIRED_PORT_STATUS_COLUMNS):
            return ws
    raise ValueError(
        "No worksheet found with all required PortStatus columns: "
        + ", ".join(REQUIRED_PORT_STATUS_COLUMNS)
    )


def get_header_map(ws: Worksheet) -> dict[str, int]:
    headers: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if value:
            headers[str(value)] = col
    return headers


def copy_cell_style(source_cell: Any, target_cell: Any) -> None:
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = copy(source_cell.number_format)
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)
    if source_cell.hyperlink:
        target_cell.hyperlink = copy(source_cell.hyperlink)
    if source_cell.comment:
        target_cell.comment = copy(source_cell.comment)


def clear_sheet(ws: Worksheet) -> None:
    ws.delete_rows(1, ws.max_row or 1)
    ws.delete_cols(1, ws.max_column or 1)
    ws.merged_cells.ranges.clear()
    ws.auto_filter.ref = None


def copy_worksheet_full(source_ws: Worksheet, target_ws: Worksheet) -> None:
    clear_sheet(target_ws)

    for col_letter, dim in source_ws.column_dimensions.items():
        target_dim = target_ws.column_dimensions[col_letter]
        if dim.width is not None:
            target_dim.width = dim.width
        target_dim.hidden = dim.hidden

    for row_idx, dim in source_ws.row_dimensions.items():
        target_dim = target_ws.row_dimensions[row_idx]
        target_dim.height = dim.height
        target_dim.hidden = dim.hidden

    for row in source_ws.iter_rows():
        for cell in row:
            target_cell = target_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            copy_cell_style(cell, target_cell)

    for merged_range in list(source_ws.merged_cells.ranges):
        target_ws.merge_cells(str(merged_range))

    if source_ws.auto_filter and source_ws.auto_filter.ref:
        target_ws.auto_filter.ref = source_ws.auto_filter.ref

    target_ws.sheet_format = copy(source_ws.sheet_format)
    target_ws.sheet_properties = copy(source_ws.sheet_properties)
    target_ws.page_setup = copy(source_ws.page_setup)
    target_ws.print_options = copy(source_ws.print_options)


def replace_placeholders_in_workbook(wb: openpyxl.Workbook, user_inputs: dict[str, str]) -> None:
    replacements = {f"<{field}>": value for field, value in user_inputs.items()}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    new_value = cell.value
                    for placeholder, value in replacements.items():
                        new_value = new_value.replace(placeholder, value)
                    if new_value != cell.value:
                        cell.value = new_value


def classify_switch_role(switch_value: Any, user_inputs: dict[str, str]) -> str | None:
    if switch_value in (None, ""):
        return None

    switch_value = str(switch_value).strip()
    old_primary = user_inputs["Old VPC Primary Switch"].strip()
    old_secondary = user_inputs["Old VPC Secondary Switch"].strip()

    if switch_value == old_primary:
        return "primary"
    if switch_value == old_secondary:
        return "secondary"
    return None


def copy_port_matrix_data(
    source_ws: Worksheet,
    target_ws: Worksheet,
    user_inputs: dict[str, str],
) -> None:
    headers = get_header_map(source_ws)
    missing = [col for col in PORT_MATRIX_COLUMNS if col not in headers]
    if missing:
        raise ValueError(f"PortStatus sheet missing columns for Port Matrix: {', '.join(missing)}")

    source_cols = [headers[name] for name in PORT_MATRIX_COLUMNS]
    clear_sheet(target_ws)

    seen: set[tuple[Any, ...]] = set()
    target_row = 1

    for source_row in range(1, source_ws.max_row + 1):
        values = [source_ws.cell(source_row, col).value for col in source_cols]
        if source_row == 1:
            key = tuple(values)
        else:
            if all(value in (None, "") for value in values):
                continue
            key = tuple(values)
            if key in seen:
                continue
            seen.add(key)

        for idx, source_col in enumerate(source_cols, start=1):
            source_cell = source_ws.cell(source_row, source_col)
            target_cell = target_ws.cell(target_row, idx, value=source_cell.value)
            copy_cell_style(source_cell, target_cell)

        source_row_dim = source_ws.row_dimensions.get(source_row)
        if source_row_dim and source_row_dim.height is not None:
            target_ws.row_dimensions[target_row].height = source_row_dim.height

        target_row += 1

    for idx in range(1, 4):
        col_letter = get_column_letter(idx)
        source_dim = source_ws.column_dimensions.get(col_letter)
        if source_dim and source_dim.width is not None:
            target_ws.column_dimensions[col_letter].width = source_dim.width

    target_ws.insert_cols(4, 2)
    target_ws.cell(1, 4, value="New Switch")
    target_ws.cell(1, 5, value="New Port")

    new_switch_1 = user_inputs["New Switch 1"]
    new_switch_2 = user_inputs["New Switch 2"]

    for row in range(2, target_ws.max_row + 1):
        switch_cell = target_ws.cell(row, 1)
        port_value = target_ws.cell(row, 2).value
        target_ws.cell(row, 5, value=port_value)

        role = classify_switch_role(switch_cell.value, user_inputs)
        if role == "primary":
            target_ws.cell(row, 4, value=new_switch_1)
        elif role == "secondary":
            target_ws.cell(row, 4, value=new_switch_2)


def mop_output_name(port_status_path: Path) -> str:
    stem = port_status_path.name[: -len(PORT_STATUS_SUFFIX)]
    return f"{stem}{MOP_SUFFIX}"


def process_port_status_file(
    folder: Path,
    template_path: Path,
    port_status_path: Path,
    user_inputs: dict[str, str],
) -> ProcessResult:
    mop_name = mop_output_name(port_status_path)
    mop_path = folder / mop_name

    try:
        shutil.copy2(template_path, mop_path)

        port_status_wb = openpyxl.load_workbook(port_status_path, data_only=False)
        source_ws = find_port_status_sheet(port_status_wb)

        mop_wb = openpyxl.load_workbook(mop_path, data_only=False)

        if "IP_MAC" not in mop_wb.sheetnames:
            raise ValueError('Template workbook is missing sheet "IP_MAC".')
        if "Port Matrix" not in mop_wb.sheetnames:
            raise ValueError('Template workbook is missing sheet "Port Matrix".')

        copy_worksheet_full(source_ws, mop_wb["IP_MAC"])
        copy_port_matrix_data(source_ws, mop_wb["Port Matrix"], user_inputs)
        replace_placeholders_in_workbook(mop_wb, user_inputs)

        mop_wb.save(mop_path)
        port_status_wb.close()
        mop_wb.close()

        return ProcessResult(
            port_status_file=port_status_path.name,
            mop_file=mop_name,
            success=True,
        )
    except Exception as exc:
        if mop_path.exists():
            mop_path.unlink(missing_ok=True)
        return ProcessResult(
            port_status_file=port_status_path.name,
            mop_file=None,
            success=False,
            error=f"{type(exc).__name__}: {exc}",
        )


def print_summary(results: list[ProcessResult]) -> None:
    created = [r for r in results if r.success]
    failed = [r for r in results if not r.success]

    print("\n" + "=" * 60)
    print("MOP CREATION SUMMARY")
    print("=" * 60)
    print(f"MOPs created: {len(created)}")
    print(f"Failed: {len(failed)}")

    if created:
        print("\nSuccessful files:")
        for result in created:
            print(f"  - {result.port_status_file} -> {result.mop_file}")

    if failed:
        print("\nFailed files:")
        for result in failed:
            print(f"  - {result.port_status_file}: {result.error}")

    print("=" * 60)


def main() -> int:
    args = parse_args()
    folder = args.folder.resolve()
    template_path = folder / TEMPLATE_NAME

    if not template_path.exists():
        print(f"Template not found: {template_path}", file=sys.stderr)
        return 1

    port_status_files = sorted(folder.glob(f"*{PORT_STATUS_SUFFIX}"))
    if not port_status_files:
        print(f"No files ending with '{PORT_STATUS_SUFFIX}' found in {folder}", file=sys.stderr)
        return 1

    results: list[ProcessResult] = []
    for port_status_path in port_status_files:
        print(f"Processing {port_status_path.name}...")
        try:
            user_inputs = load_user_inputs(args.config, port_status_path.name)
        except SystemExit as exc:
            print(str(exc), file=sys.stderr)
            return 1
        except Exception as exc:
            print(f"  FAILED to load inputs: {exc}")
            results.append(
                ProcessResult(
                    port_status_file=port_status_path.name,
                    mop_file=None,
                    success=False,
                    error=f"Input error: {exc}",
                )
            )
            continue

        result = process_port_status_file(folder, template_path, port_status_path, user_inputs)
        results.append(result)
        if result.success:
            print(f"  Created {result.mop_file}")
        else:
            print(f"  FAILED: {result.error}")

    print_summary(results)

    # Post-processing: Add show-run config sheets to successfully created MOPs
    successful_mops = [r for r in results if r.success and r.mop_file]
    if successful_mops:
        print("\n" + "=" * 60)
        print("ADDING SHOW-RUN CONFIG SHEETS")
        print("=" * 60)
        try:
            from add_shrun_to_mop import (
                load_mastersheet,
                build_text_file_index,
                find_text_files_for_mop,
                apply_all_modifications,
                add_config_sheet_to_mop,
            )

            mastersheet_entries = load_mastersheet(folder)
            text_file_index = build_text_file_index(folder)

            config_data = None
            config_path_json = folder / "mop_inputs.json"
            if config_path_json.exists():
                config_data = json.loads(config_path_json.read_text(encoding="utf-8"))

            for result in successful_mops:
                mop_path = folder / result.mop_file
                if not mop_path.exists():
                    continue
                print(f"\n  {result.mop_file}:")
                text_files = find_text_files_for_mop(
                    result.mop_file, mastersheet_entries, text_file_index, config_data
                )
                if not text_files:
                    print("    No matching text files found.")
                    continue
                for txt_path, new_vpc in text_files:
                    try:
                        original_config = txt_path.read_text(encoding="utf-8", errors="ignore")
                        modified_config = apply_all_modifications(original_config, new_vpc)
                        sheet_name = txt_path.stem[:31]
                        add_config_sheet_to_mop(mop_path, sheet_name, modified_config)
                        print(f"    Added sheet: '{sheet_name}'")
                    except Exception as exc:
                        print(f"    ERROR ({txt_path.name}): {exc}")
        except ImportError:
            print("  WARNING: add_shrun_to_mop.py not found. Skipping show-run sheets.")
        except Exception as exc:
            print(f"  ERROR during show-run processing: {exc}")

    return 0 if all(r.success for r in results) else 2


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception:
        traceback.print_exc()
        raise SystemExit(1)
