#!/usr/bin/env python3
"""
Generate mop_inputs.json from Master Sheet v1.4.xlsx by matching
_PortStatus.xlsx filenames to master sheet rows.
"""

import json
import re
import sys
from pathlib import Path

import openpyxl

MASTER_SHEET = "Master Sheet v1.4.xlsx"
PORT_STATUS_SUFFIX = "_PortStatus.xlsx"
OUTPUT_CONFIG = "mop_inputs.json"

FOLDER = Path(__file__).resolve().parent


def extract_old_switch_numbers(filename: str) -> tuple[str, str]:
    """Extract the two old switch numbers from a PortStatus filename.
    Returns raw strings preserving leading zeros."""
    stem = filename.replace(PORT_STATUS_SUFFIX, "")
    # Match "Old <num1> <num2>" or "Old <num1>-<num2>"
    match = re.match(r"Old\s+(\d+)[\s\-]+(\d+)", stem)
    if not match:
        raise ValueError(f"Cannot extract old switch numbers from: {filename}")
    return match.group(1), match.group(2)


def extract_switch_number_from_hostname(hostname: str) -> str | None:
    """Extract the switch number from an Old Hostname value in the master sheet.
    Returns the raw string preserving leading zeros."""
    if not hostname:
        return None
    # Take first part before ">" if present
    first_part = hostname.split(">")[0].strip()
    # Look for AS followed by digits at end, or SW- followed by digits, 
    # or just -<digits> at the end (e.g., "PRI-34")
    match = re.search(r"(?:AS|SW[- ]?)(\d+)\s*$", first_part, re.IGNORECASE)
    if match:
        return match.group(1)
    # Fallback: match trailing digits after a dash (e.g., "PRI-34")
    match = re.search(r"-(\d+)\s*$", first_part)
    if match:
        return match.group(1)
    return None


def clean_hostname(value: str, take_first: bool = True) -> str:
    """Clean hostname value - take part before '>' and strip."""
    if not value:
        return ""
    value = str(value).strip()
    if ">" in value:
        parts = value.split(">")
        return parts[0].strip() if take_first else parts[-1].strip()
    return value


def clean_ip(value: str) -> str:
    """Extract just the IP address from values like '192.168.242.61 [updated]'."""
    if not value or str(value).strip() in ("#N/A", "None", ""):
        return ""
    value = str(value).strip()
    # Remove "[updated]" suffix
    value = re.sub(r"\s*\[updated\]", "", value)
    # Take first IP if there's a ">" separator
    if ">" in value:
        value = value.split(">")[0].strip()
    # Extract IP pattern
    match = re.search(r"(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})", value)
    return match.group(1) if match else value.strip()


def clean_new_hostname(value: str) -> str:
    """Clean new hostname - take first part before '>' if present."""
    if not value or str(value).strip() in ("#N/A", "None", ""):
        return ""
    value = str(value).strip()
    if ">" in value:
        value = value.split(">")[0].strip()
    return value


def main():
    master_path = FOLDER / MASTER_SHEET
    if not master_path.exists():
        print(f"ERROR: Master sheet not found: {master_path}", file=sys.stderr)
        return 1

    # Load master sheet
    wb = openpyxl.load_workbook(master_path, data_only=True)
    ws = wb.active

    # Build a lookup: switch_number (as raw string) -> row data
    # We store both the raw string key and an int-based fallback
    switch_lookup: dict[str, dict] = {}
    for row in range(2, ws.max_row + 1):
        hostname = ws.cell(row, 2).value  # Column B: Old Hostname
        if not hostname:
            continue

        switch_num = extract_switch_number_from_hostname(str(hostname))
        if switch_num is None:
            continue

        switch_lookup[switch_num] = {
            "row": row,
            "old_hostname": clean_hostname(str(hostname), take_first=True),
            "old_sn": str(ws.cell(row, 4).value or "").strip(),        # Column D
            "new_sn": str(ws.cell(row, 6).value or "").strip(),        # Column F
            "new_hostname": clean_new_hostname(ws.cell(row, 8).value), # Column H
            "current_oob_ip": clean_ip(ws.cell(row, 9).value),         # Column I
            "new_oob_ip": clean_ip(ws.cell(row, 23).value),            # Column W
            "vpc_domain": str(ws.cell(row, 25).value or "").strip(),   # Column Y
        }

    # Find all PortStatus files
    port_status_files = sorted(
        f.name for f in FOLDER.iterdir()
        if f.name.endswith(PORT_STATUS_SUFFIX) and not f.name.startswith("~$")
    )

    print(f"Found {len(port_status_files)} PortStatus files")
    print(f"Master sheet has {len(switch_lookup)} switch entries")
    print()

    # Build config
    config = {"files": {}}
    errors = []

    for ps_file in port_status_files:
        try:
            num1_str, num2_str = extract_old_switch_numbers(ps_file)
        except ValueError as e:
            errors.append(f"  {ps_file}: {e}")
            continue

        # Try exact string match first, then fallback to int-based match
        def find_switch(num_str):
            if num_str in switch_lookup:
                return switch_lookup[num_str]
            # Fallback: try matching by integer value (strip leading zeros)
            num_int = str(int(num_str))
            if num_int in switch_lookup:
                return switch_lookup[num_int]
            return None

        primary = find_switch(num1_str)
        secondary = find_switch(num2_str)

        if primary is None:
            errors.append(f"  {ps_file}: Old switch {num1_str} not found in master sheet")
            continue
        if secondary is None:
            errors.append(f"  {ps_file}: Old switch {num2_str} not found in master sheet")
            continue

        # Determine VPC Domain - use primary's value, fall back to secondary's
        vpc_domain = primary["vpc_domain"]
        if not vpc_domain or vpc_domain == "None":
            vpc_domain = secondary["vpc_domain"]
        if not vpc_domain or vpc_domain == "None":
            vpc_domain = ""

        config["files"][ps_file] = {
            "Old VPC Primary Switch": primary["old_hostname"],
            "Old VPC Secondary Switch": secondary["old_hostname"],
            "New Switch 1": primary["new_hostname"],
            "New Switch 2": secondary["new_hostname"],
            "New VPC ID": vpc_domain,
            "Old VPC Primary Switch mgmt IP": primary["current_oob_ip"],
            "Old VPC Secondary Switch mgmt IP": secondary["current_oob_ip"],
            "Old VPC Primary Switch SN": primary["old_sn"],
            "Old VPC Secondary Switch SN": secondary["old_sn"],
            "New Switch 1 mgmt IP": primary["new_oob_ip"],
            "New Switch 2 mgmt IP": secondary["new_oob_ip"],
            "New Switch 1 SN": primary["new_sn"],
            "New Switch 2 SN": secondary["new_sn"],
        }

        print(f"  Matched: {ps_file}")
        print(f"    Primary (Old {num1_str}): {primary['old_hostname']} -> {primary['new_hostname']}")
        print(f"    Secondary (Old {num2_str}): {secondary['old_hostname']} -> {secondary['new_hostname']}")
        print(f"    VPC Domain: {vpc_domain}")
        print()

    if errors:
        print("\nErrors:")
        for e in errors:
            print(e)
        print()

    # Write config
    output_path = FOLDER / OUTPUT_CONFIG
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)

    print(f"\nConfig written to: {output_path}")
    print(f"Total files configured: {len(config['files'])}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
