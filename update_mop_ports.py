#!/usr/bin/env python3
"""
Post-process generated MOP files to replace port placeholders in the
'Configs & Roll Back Plan' sheet using data from the 'Port Matrix' sheet.
"""

import json
import re
import sys
from pathlib import Path

import openpyxl

FOLDER = Path(__file__).resolve().parent
CONFIG_FILE = FOLDER / "mop_inputs.json"
MOP_SUFFIX = "_MOP.xlsx"


def compress_port_ranges(ports: list[str]) -> str:
    """
    Compress a list of interface names into NX-OS range notation.
    E.g., ['Eth1/1', 'Eth1/2', 'Eth1/3', 'Eth1/5'] -> 'Eth1/1-3, Eth1/5'
    """
    if not ports:
        return ""

    # Group ports by prefix (everything before the last number)
    groups: dict[str, list[int]] = {}
    port_order: list[str] = []  # Track order of prefixes

    for port in ports:
        match = re.match(r"(.+/)(\d+)$", port)
        if match:
            prefix = match.group(1)
            num = int(match.group(2))
            if prefix not in groups:
                groups[prefix] = []
                port_order.append(prefix)
            groups[prefix].append(num)
        else:
            # Can't parse, keep as-is
            if port not in groups:
                groups[port] = []
                port_order.append(port)

    result_parts = []
    for prefix in port_order:
        nums = sorted(groups[prefix])
        if not nums:
            result_parts.append(prefix.rstrip("/"))
            continue

        # Build ranges from sorted numbers
        ranges = []
        start = nums[0]
        end = nums[0]
        for n in nums[1:]:
            if n == end + 1:
                end = n
            else:
                ranges.append((start, end))
                start = n
                end = n
        ranges.append((start, end))

        for s, e in ranges:
            if s == e:
                result_parts.append(f"{prefix}{s}")
            else:
                result_parts.append(f"{prefix}{s}-{e}")

    return ", ".join(result_parts)


def identify_switch_role(switch_name: str, primary_hostname: str, secondary_hostname: str) -> str | None:
    """Determine if a Port Matrix switch name is primary or secondary."""
    if not switch_name:
        return None

    switch_name_clean = str(switch_name).strip()

    # Check if the config hostname is a prefix/substring of the switch name
    if primary_hostname and switch_name_clean.startswith(primary_hostname):
        return "primary"
    if secondary_hostname and switch_name_clean.startswith(secondary_hostname):
        return "secondary"

    # Fallback: check if contained
    if primary_hostname and primary_hostname in switch_name_clean:
        return "primary"
    if secondary_hostname and secondary_hostname in switch_name_clean:
        return "secondary"

    return None


def process_mop_file(mop_path: Path, user_inputs: dict[str, str]) -> bool:
    """Process a single MOP file to replace port placeholders."""
    try:
        wb = openpyxl.load_workbook(mop_path)
    except Exception as e:
        print(f"  ERROR loading {mop_path.name}: {e}")
        return False

    if "Port Matrix" not in wb.sheetnames:
        print(f"  SKIP {mop_path.name}: no 'Port Matrix' sheet")
        return False
    if "Configs & Roll Back Plan" not in wb.sheetnames:
        print(f"  SKIP {mop_path.name}: no 'Configs & Roll Back Plan' sheet")
        return False

    pm_ws = wb["Port Matrix"]
    primary_hostname = user_inputs["Old VPC Primary Switch"]
    secondary_hostname = user_inputs["Old VPC Secondary Switch"]

    # Collect ports by role and status
    # For "Old" placeholders, use Column B (Port)
    # For "New" placeholders, use Column E (New Port)
    primary_old_as_ports = []  # Active Standby + Standalone for primary
    primary_old_vpc_ports = []  # VPC for primary
    primary_new_as_ports = []
    primary_new_vpc_ports = []
    secondary_old_as_ports = []
    secondary_old_vpc_ports = []
    secondary_new_as_ports = []
    secondary_new_vpc_ports = []

    # If we can't match by hostname, use order (first switch = primary, second = secondary)
    unique_switches = []
    for row in range(2, pm_ws.max_row + 1):
        sw = pm_ws.cell(row, 1).value
        if sw and sw not in unique_switches:
            unique_switches.append(sw)

    # Try to identify which is primary/secondary
    switch_roles = {}
    for sw in unique_switches:
        role = identify_switch_role(sw, primary_hostname, secondary_hostname)
        if role:
            switch_roles[sw] = role

    # Fallback: if no roles identified, assume order
    if not switch_roles and len(unique_switches) >= 2:
        switch_roles[unique_switches[0]] = "primary"
        switch_roles[unique_switches[1]] = "secondary"
    elif len(switch_roles) == 1 and len(unique_switches) >= 2:
        # One matched, assign the other
        assigned_role = list(switch_roles.values())[0]
        other_role = "secondary" if assigned_role == "primary" else "primary"
        for sw in unique_switches:
            if sw not in switch_roles:
                switch_roles[sw] = other_role
                break

    # Now iterate through Port Matrix and collect ports
    for row in range(2, pm_ws.max_row + 1):
        switch = pm_ws.cell(row, 1).value
        port = pm_ws.cell(row, 2).value  # Column B: Port (old)
        status = pm_ws.cell(row, 3).value  # Column C: Port Status
        new_port = pm_ws.cell(row, 5).value  # Column E: New Port

        if not switch or not port or not status:
            continue

        status_lower = str(status).strip().lower()
        role = switch_roles.get(switch)

        if not role:
            continue

        # Classify status
        is_as_s = status_lower in ("active standby", "standalone")
        is_vpc = status_lower == "vpc"

        if role == "primary":
            if is_as_s:
                primary_old_as_ports.append(str(port).strip())
                if new_port:
                    primary_new_as_ports.append(str(new_port).strip())
            elif is_vpc:
                primary_old_vpc_ports.append(str(port).strip())
                if new_port:
                    primary_new_vpc_ports.append(str(new_port).strip())
        elif role == "secondary":
            if is_as_s:
                secondary_old_as_ports.append(str(port).strip())
                if new_port:
                    secondary_new_as_ports.append(str(new_port).strip())
            elif is_vpc:
                secondary_old_vpc_ports.append(str(port).strip())
                if new_port:
                    secondary_new_vpc_ports.append(str(new_port).strip())

    # Build replacement map
    replacements = {
        "<Old VPC Primary Switch A/S, S ports>": compress_port_ranges(primary_old_as_ports),
        "<Old VPC Primary Switch VPC ports>": compress_port_ranges(primary_old_vpc_ports),
        "<New Switch 1 A/S, S ports>": compress_port_ranges(primary_new_as_ports),
        "<New Switch 1 VPC ports>": compress_port_ranges(primary_new_vpc_ports),
        "<Old VPC Secondary Switch A/S, S ports>": compress_port_ranges(secondary_old_as_ports),
        "<Old VPC Secondary Switch VPC ports>": compress_port_ranges(secondary_old_vpc_ports),
        "<New Switch 2 A/S, S ports>": compress_port_ranges(secondary_new_as_ports),
        "<New Switch 2 VPC ports>": compress_port_ranges(secondary_new_vpc_ports),
    }

    # Apply replacements in Configs & Roll Back Plan sheet
    cr_ws = wb["Configs & Roll Back Plan"]
    replacements_made = 0
    for row in range(1, cr_ws.max_row + 1):
        for col in range(1, cr_ws.max_column + 1):
            cell_val = cr_ws.cell(row, col).value
            if cell_val and isinstance(cell_val, str):
                new_val = cell_val
                for placeholder, port_list in replacements.items():
                    if placeholder in new_val:
                        new_val = new_val.replace(placeholder, port_list)
                        replacements_made += 1
                if new_val != cell_val:
                    cr_ws.cell(row, col).value = new_val

    # Also fix the Port Matrix column D (New Switch) while we're here
    new_switch_1 = user_inputs["New Switch 1"]
    new_switch_2 = user_inputs["New Switch 2"]
    for row in range(2, pm_ws.max_row + 1):
        switch = pm_ws.cell(row, 1).value
        role = switch_roles.get(switch)
        if role == "primary":
            pm_ws.cell(row, 4).value = new_switch_1
        elif role == "secondary":
            pm_ws.cell(row, 4).value = new_switch_2

    wb.save(mop_path)
    wb.close()

    print(f"  OK {mop_path.name}: {replacements_made} placeholder replacements")
    print(f"      Primary A/S,S: {len(primary_old_as_ports)} ports, VPC: {len(primary_old_vpc_ports)} ports")
    print(f"      Secondary A/S,S: {len(secondary_old_as_ports)} ports, VPC: {len(secondary_old_vpc_ports)} ports")
    return True


def main() -> int:
    if not CONFIG_FILE.exists():
        print(f"ERROR: Config not found: {CONFIG_FILE}", file=sys.stderr)
        return 1

    with open(CONFIG_FILE, encoding="utf-8") as f:
        config = json.load(f)

    mop_files = sorted(FOLDER.glob(f"*{MOP_SUFFIX}"))
    if not mop_files:
        print("No MOP files found to process.")
        return 1

    print(f"Found {len(mop_files)} MOP files to process\n")

    success_count = 0
    for mop_path in mop_files:
        # Derive the PortStatus filename to look up config
        ps_name = mop_path.name.replace(MOP_SUFFIX, "_PortStatus.xlsx")
        if ps_name not in config["files"]:
            print(f"  SKIP {mop_path.name}: no config entry for {ps_name}")
            continue

        user_inputs = config["files"][ps_name]
        if process_mop_file(mop_path, user_inputs):
            success_count += 1

    print(f"\nDone. {success_count}/{len(mop_files)} files processed successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
