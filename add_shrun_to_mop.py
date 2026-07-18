#!/usr/bin/env python3
"""
Add modified 'show run' configuration sheets to MOP workbooks.

For each MOP file, this script:
1. Identifies the corresponding sh_run text files (primary & secondary switches)
   by matching VPC domain in the running config to the mastersheet's Current VPC Domain.
2. Applies the following modifications to the configs:
   a) Changes the vPC domain number to the new VPC number (from Column Y in DMZ_Mastersheet).
   b) Removes MST configuration and replaces with RPVST (rapid-pvst).
   c) Adds MTU 9216 to uplink interfaces (Ethernet1/51-54).
   d) Removes peer-gateway and peer-switch from vpc domain config.
3. Adds new sheet(s) in the MOP workbook named after the text file(s).

Usage:
    python3 add_shrun_to_mop.py                    # process all MOP files
    python3 add_shrun_to_mop.py --mop "Old 011 012 (229 230) New 3111 3112_MOP.xlsx"  # single MOP
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import openpyxl
from collections import Counter
from copy import copy
from openpyxl.styles import Font, Alignment

FOLDER = Path(__file__).resolve().parent
MASTERSHEET = "DMZ_Mastersheet.xlsx"
CONFIG_FILE = FOLDER / "mop_inputs.json"
MOP_SUFFIX = "_MOP.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Add modified show-run sheets to MOP workbooks.")
    parser.add_argument("--mop", type=str, help="Process a specific MOP file only.")
    parser.add_argument(
        "--folder",
        type=Path,
        default=FOLDER,
        help="Folder containing MOP files and text configs.",
    )
    return parser.parse_args()


def extract_numeric(value: str) -> str | None:
    """Extract the first numeric value from a string like '311' or '11 (wrongly configured)'."""
    if not value:
        return None
    m = re.match(r"(\d+)", str(value).strip())
    return m.group(1) if m else None


def extract_location(hostname: str) -> str | None:
    """
    Extract the location identifier from a hostname.
    E.g., 'HYD-DMZ-R3A2-PRI-AS011' -> 'R3A2'
          'HYD-DMZ-R1AN-PRI-AS17' -> 'R1AN'
          'HYDDC1-DMZ-R02A01-AS135' -> 'R02A01'
    """
    # Match the location segment between DMZ- and the next - followed by
    # PRI/SEC/AS/SW/OOB/CON etc.
    m = re.search(r"DMZ-((?:N\d+)?R[\w]+?)(?:-(?:PRI|SEC|AS|SW|OOB|CON|Netbackup|NSE))", hostname)
    if m:
        return m.group(1)
    # Fallback: match between DMZ- and -AS/SW/number
    m = re.search(r"DMZ-([\w]+?)-(?:AS|SW|CON|LC|UC)", hostname)
    if m:
        return m.group(1)
    return None


def extract_switch_number(hostname: str) -> str | None:
    """Extract the switch number from a hostname, preserving leading zeros.
    E.g., AS011 -> '011', AS111 -> '111', SW97 -> '97'."""
    if not hostname:
        return None
    m = re.search(r"(?:AS|SW[- ]?)(\d+)\s*$", hostname, re.IGNORECASE)
    if m:
        return m.group(1)
    m = re.search(r"-(\d+)\s*$", hostname)
    if m:
        return m.group(1)
    return None


def load_mastersheet(folder: Path) -> list[dict]:
    """
    Load DMZ_Mastersheet.xlsx and return list of entries with old hostname,
    current hostname, current VPC domain, and new VPC domain.
    """
    master_path = folder / MASTERSHEET
    if not master_path.exists():
        print(f"ERROR: Mastersheet not found: {master_path}", file=sys.stderr)
        sys.exit(1)

    wb = openpyxl.load_workbook(master_path, data_only=True)
    ws = wb.active

    entries = []
    for row in range(2, ws.max_row + 1):
        old_hostname_raw = ws.cell(row, 2).value   # Column B: Old Hostname
        current_vpc_raw = ws.cell(row, 24).value   # Column X: Current VPC Domain
        new_vpc_raw = ws.cell(row, 25).value       # Column Y: New VPC Domain

        if not old_hostname_raw:
            continue

        old_hostname_raw = str(old_hostname_raw).strip()

        # Parse "OLD > CURRENT" format
        if ">" in old_hostname_raw:
            parts = old_hostname_raw.split(">")
            old_hostname = parts[0].strip()
            current_hostname = parts[-1].strip()
        else:
            old_hostname = old_hostname_raw
            current_hostname = old_hostname_raw

        current_vpc = extract_numeric(str(current_vpc_raw)) if current_vpc_raw else None
        new_vpc = str(new_vpc_raw).strip() if new_vpc_raw and str(new_vpc_raw).strip() != "None" else None

        old_switch_num = extract_switch_number(old_hostname)

        entries.append({
            "old_hostname": old_hostname,
            "current_hostname": current_hostname,
            "old_switch_num": old_switch_num,
            "current_vpc": current_vpc,
            "new_vpc": new_vpc,
            "location": extract_location(old_hostname),
        })

    wb.close()
    return entries


def build_text_file_index(folder: Path) -> list[dict]:
    """
    Index all text files: extract hostname, vpc domain, location, and switch number.
    """
    index = []
    for txt_file in sorted(folder.glob("*.txt")):
        if txt_file.name.startswith("cleaned"):
            continue

        hostname = None
        vpc_domain = None
        try:
            with open(txt_file, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    stripped = line.strip()
                    if stripped.startswith("hostname "):
                        hostname = stripped[9:].strip()
                    m = re.match(r"^vpc domain (\d+)", stripped)
                    if m:
                        vpc_domain = m.group(1)
                    if hostname and vpc_domain:
                        break
        except Exception:
            continue

        fname = txt_file.stem
        location = extract_location(fname)
        switch_num = extract_switch_number(fname)

        index.append({
            "path": txt_file,
            "filename": txt_file.name,
            "stem": fname,
            "hostname": hostname or fname,
            "vpc_domain": vpc_domain,
            "location": location,
            "switch_num": switch_num,
        })

    return index


def find_text_files_for_mop(
    mop_name: str,
    mastersheet_entries: list[dict],
    text_file_index: list[dict],
    config: dict | None,
) -> list[tuple[Path, str | None]]:
    """
    Find text files corresponding to a MOP using multi-factor matching:
    1. From mop_inputs.json, get old switch hostnames
    2. Find mastersheet entries for those old switches
    3. Get Current VPC Domain from mastersheet
    4. Find text files with matching VPC domain
    5. Disambiguate using location if needed
    """
    results = []

    # Get config for this MOP from mop_inputs.json
    new_vpc_from_config = None
    old_primary_hostname = None
    old_secondary_hostname = None

    if config and "files" in config:
        ps_name = mop_name.replace(MOP_SUFFIX, "_PortStatus.xlsx")
        file_config = config["files"].get(ps_name, {})
        new_vpc_from_config = file_config.get("New VPC ID")
        old_primary_hostname = file_config.get("Old VPC Primary Switch")
        old_secondary_hostname = file_config.get("Old VPC Secondary Switch")

    # Extract old switch numbers from MOP filename
    stem = mop_name.replace(MOP_SUFFIX, "")
    old_match = re.search(r"Old\s+([\d]+)[\s\-]+([\d]+)", stem)
    old_nums = []
    if old_match:
        old_nums = [old_match.group(1), old_match.group(2)]

    # Find mastersheet entries for these old switch numbers
    matched_ms_entries = []
    for num in old_nums:
        num_stripped = str(int(num))  # Remove leading zeros for fallback
        found = False
        # First pass: exact match (preserving leading zeros)
        for entry in mastersheet_entries:
            if entry["old_switch_num"] and entry["old_switch_num"] == num:
                matched_ms_entries.append(entry)
                found = True
                break
        # Second pass: stripped match (only if exact didn't work)
        if not found:
            for entry in mastersheet_entries:
                if entry["old_switch_num"] and str(int(entry["old_switch_num"])) == num_stripped:
                    matched_ms_entries.append(entry)
                    break

    # Strategy 1: Match per-switch using VPC domain + hostname pattern disambiguation
    if matched_ms_entries:
        for entry in matched_ms_entries:
            current_vpc = entry.get("current_vpc")
            if not current_vpc:
                continue

            # Find text files with this VPC domain
            matching_files = [
                tf for tf in text_file_index if tf["vpc_domain"] == current_vpc
            ]

            if len(matching_files) == 1:
                if matching_files[0]["path"] not in [r[0] for r in results]:
                    results.append((matching_files[0]["path"], new_vpc_from_config or entry.get("new_vpc")))
            elif len(matching_files) >= 2:
                # Extract pattern from OLD hostname for disambiguation
                # E.g., "HYD-DMZ-R3AN-PRI-AS11" → "R3AN-PRI"
                old_pattern = None
                m = re.search(r"DMZ-(.+?)(?:-AS\d*|-SW\d*)?$", entry["old_hostname"])
                if m:
                    old_pattern = m.group(1)

                best_match = None
                best_score = -1

                for tf in matching_files:
                    if tf["path"] in [r[0] for r in results]:
                        continue
                    score = 0
                    tf_stem = tf["stem"]

                    # Check if old hostname pattern appears in text filename
                    if old_pattern and old_pattern in tf_stem:
                        score += 10

                    # Check if old switch number is embedded in text filename
                    old_num = entry.get("old_switch_num", "")
                    if old_num:
                        # Look for the number embedded in the name (e.g., "R3AN13" has "13")
                        if re.search(r"(?:^|[A-Z-])" + re.escape(old_num) + r"(?:$|[-.])", tf_stem):
                            score += 5

                    # Check location match
                    if entry["location"] and tf.get("location") == entry["location"]:
                        score += 3

                    if score > best_score:
                        best_score = score
                        best_match = tf

                if best_match:
                    results.append((best_match["path"], new_vpc_from_config or entry.get("new_vpc")))

    # Strategy 2: If no results yet, try matching by old hostname location
    if not results and (old_primary_hostname or old_secondary_hostname):
        hostnames_to_match = [h for h in [old_primary_hostname, old_secondary_hostname] if h]
        for hostname in hostnames_to_match:
            loc = extract_location(hostname)
            if not loc:
                continue
            # Find text files at same location
            loc_matches = [tf for tf in text_file_index if tf["location"] == loc and tf["vpc_domain"]]
            if loc_matches:
                # Pick the one whose VPC domain matches a mastersheet current VPC
                for tf in loc_matches:
                    if tf["path"] not in [r[0] for r in results]:
                        results.append((tf["path"], new_vpc_from_config))

    # Strategy 3: Direct filename number matching (parenthesized numbers = switch nums)
    if not results:
        paren_match = re.search(r"\(\s*([\d]+)\s+([\d]+)\s*\)", stem)
        if paren_match:
            paren_nums = [paren_match.group(1), paren_match.group(2)]
            for num in paren_nums:
                num_stripped = str(int(num))
                for tf in text_file_index:
                    if tf["switch_num"] and tf["switch_num"] == num_stripped:
                        if tf["path"] not in [r[0] for r in results]:
                            results.append((tf["path"], new_vpc_from_config))

    # Deduplicate
    seen = set()
    deduped = []
    for path, vpc in results:
        if path not in seen:
            seen.add(path)
            deduped.append((path, vpc))
    return deduped


# ─── Configuration modification functions ─────────────────────────────────────


def modify_vpc_domain(lines: list[str], new_vpc: str) -> list[str]:
    """Change the vPC domain number to the new value."""
    result = []
    for line in lines:
        if re.match(r"^vpc domain \d+", line):
            result.append(f"vpc domain {new_vpc}")
        else:
            result.append(line)
    return result


def remove_mst_add_rpvst(lines: list[str]) -> list[str]:
    """
    Remove MST configuration and replace with RPVST:
    - Replace 'spanning-tree mode mst' with 'spanning-tree mode rapid-pvst'
    - Remove the entire 'spanning-tree mst configuration' block
    """
    result = []
    in_mst_config = False

    for line in lines:
        # Replace spanning-tree mode mst -> rapid-pvst
        if re.match(r"^spanning-tree mode mst\s*$", line):
            result.append("spanning-tree mode rapid-pvst")
            continue

        # Detect start of MST config block
        if re.match(r"^spanning-tree mst configuration\s*$", line):
            in_mst_config = True
            continue

        # If we're inside MST config block, skip indented lines
        if in_mst_config:
            if line.startswith("  ") or line.startswith("\t"):
                continue
            else:
                # Non-indented line (including empty) means end of MST config block
                in_mst_config = False
                result.append(line)
                continue

        result.append(line)

    return result


def add_mtu_to_uplinks(lines: list[str]) -> list[str]:
    """Add MTU 9216 to uplink interfaces (Ethernet1/51-54) if not already present."""
    result = []
    i = 0
    while i < len(lines):
        line = lines[i]
        result.append(line)

        # Check if this is an uplink interface declaration
        match = re.match(r"^interface (Ethernet1/5[1-4])\s*$", line)
        if match:
            # Collect the interface block lines
            i += 1
            interface_lines = []
            has_mtu = False

            while i < len(lines):
                # Interface block ends at next non-indented line or next 'interface' line
                if not lines[i].startswith("  ") and not lines[i].startswith("\t"):
                    break
                if re.match(r"^\s+mtu\s+", lines[i]):
                    has_mtu = True
                    interface_lines.append("  mtu 9216")
                else:
                    interface_lines.append(lines[i])
                i += 1

            # If no MTU line exists, add after switchport/description lines
            if not has_mtu:
                insert_pos = 0
                for idx, iline in enumerate(interface_lines):
                    if iline.strip().startswith("switchport") or iline.strip().startswith("description"):
                        insert_pos = idx + 1
                interface_lines.insert(insert_pos, "  mtu 9216")

            result.extend(interface_lines)
            continue

        i += 1

    return result


def remove_peer_gateway_and_switch(lines: list[str]) -> list[str]:
    """Remove peer-gateway and peer-switch from vpc domain config."""
    result = []
    for line in lines:
        stripped = line.strip()
        if stripped == "peer-gateway" or stripped == "peer-switch":
            continue
        result.append(line)
    return result


def apply_all_modifications(config_text: str, new_vpc: str | None) -> str:
    """Apply all 4 modifications to the config text."""
    lines = config_text.splitlines()

    # 1. Change vPC domain number
    if new_vpc:
        lines = modify_vpc_domain(lines, new_vpc)

    # 2. Remove MST, add RPVST
    lines = remove_mst_add_rpvst(lines)

    # 3. Add MTU 9216 to uplinks (Eth1/51-54)
    lines = add_mtu_to_uplinks(lines)

    # 4. Remove peer-gateway and peer-switch
    lines = remove_peer_gateway_and_switch(lines)

    return "\n".join(lines)


# ─── Sheet creation ───────────────────────────────────────────────────────────


def detect_mop_font(wb: openpyxl.Workbook) -> Font:
    """Detect the dominant font from existing sheets in the MOP workbook.
    Checks 'Configs & Roll Back Plan' first, then falls back to other sheets."""
    font_counter: Counter = Counter()

    # Prefer the 'Configs & Roll Back Plan' sheet as the reference
    preferred_sheets = ["Configs & Roll Back Plan", "Switch Details", "Summary"]
    check_sheets = [s for s in preferred_sheets if s in wb.sheetnames]
    if not check_sheets:
        check_sheets = [s for s in wb.sheetnames if not s.startswith("~")]

    for sname in check_sheets:
        ws = wb[sname]
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 50),
                                min_col=1, max_col=min(ws.max_column or 1, 20)):
            for cell in row:
                if cell.value is not None and cell.font and cell.font.name:
                    key = (cell.font.name, cell.font.size, cell.font.bold)
                    font_counter[key] += 1
        if font_counter:
            break  # Use the first sheet that has data

    if font_counter:
        best = font_counter.most_common(1)[0][0]
        return Font(name=best[0], size=best[1], bold=best[2])

    # Fallback if no font detected
    return Font(name="Calibri", size=14)


def add_config_sheet_to_mop(
    mop_path: Path,
    sheet_name: str,
    modified_config: str,
) -> None:
    """Add a new sheet to the MOP workbook with the modified config."""
    wb = openpyxl.load_workbook(mop_path)

    # Detect the MOP's existing font style
    mop_font = detect_mop_font(wb)

    # Truncate sheet name to 31 chars (Excel limit)
    safe_name = sheet_name[:31]

    # Remove existing sheet if it exists
    if safe_name in wb.sheetnames:
        del wb[safe_name]

    ws = wb.create_sheet(title=safe_name)

    # Write config line by line using the detected MOP font
    for row_idx, line in enumerate(modified_config.splitlines(), start=1):
        cell = ws.cell(row=row_idx, column=1, value=line)
        cell.font = copy(mop_font)
        cell.alignment = Alignment(wrap_text=False, horizontal="left", vertical="top")

    # Set column width
    ws.column_dimensions["A"].width = 120

    wb.save(mop_path)
    wb.close()


def find_mop_files(folder: Path, specific_mop: str | None = None) -> list[Path]:
    """Find MOP files to process."""
    if specific_mop:
        mop_path = folder / specific_mop
        if not mop_path.exists():
            print(f"ERROR: MOP file not found: {mop_path}", file=sys.stderr)
            sys.exit(1)
        return [mop_path]

    mop_files = sorted(
        f for f in folder.glob(f"*{MOP_SUFFIX}")
        if not f.name.startswith("~$")
    )
    return mop_files


def main() -> int:
    args = parse_args()
    folder = args.folder.resolve()

    print("Loading DMZ_Mastersheet.xlsx...")
    mastersheet_entries = load_mastersheet(folder)
    print(f"  Found {len(mastersheet_entries)} entries in mastersheet")

    print("Indexing text files (reading VPC domains)...")
    text_file_index = build_text_file_index(folder)
    print(f"  Indexed {len(text_file_index)} text files")

    # Load mop_inputs.json if available
    config = None
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            config = json.load(f)
        print(f"  Loaded mop_inputs.json with {len(config.get('files', {}))} entries")

    # Find MOP files
    mop_files = find_mop_files(folder, args.mop)
    if not mop_files:
        print("No MOP files found to process.", file=sys.stderr)
        return 1

    print(f"\nProcessing {len(mop_files)} MOP file(s)...\n")

    success_count = 0
    fail_count = 0

    for mop_path in mop_files:
        print(f"MOP: {mop_path.name}")

        # Find corresponding text files
        text_files = find_text_files_for_mop(
            mop_path.name, mastersheet_entries, text_file_index, config
        )

        if not text_files:
            print(f"  WARNING: No matching text files found. Skipping.")
            fail_count += 1
            continue

        for txt_path, new_vpc in text_files:
            print(f"  Processing: {txt_path.name} (New VPC: {new_vpc})")

            # Read the original config
            try:
                with open(txt_path, "r", encoding="utf-8", errors="ignore") as f:
                    original_config = f.read()
            except Exception as e:
                print(f"    ERROR reading file: {e}")
                fail_count += 1
                continue

            # Apply modifications
            modified_config = apply_all_modifications(original_config, new_vpc)

            # Create sheet name from text file name (truncate for Excel 31-char limit)
            sheet_name = txt_path.stem
            if len(sheet_name) > 31:
                sheet_name = sheet_name[:31]

            # Add sheet to MOP
            try:
                add_config_sheet_to_mop(mop_path, sheet_name, modified_config)
                print(f"    Added sheet: '{sheet_name}'")
                success_count += 1
            except Exception as e:
                print(f"    ERROR adding sheet: {e}")
                fail_count += 1

    print(f"\n{'=' * 60}")
    print("SUMMARY")
    print(f"{'=' * 60}")
    print(f"Sheets added successfully: {success_count}")
    print(f"Failed: {fail_count}")
    print(f"{'=' * 60}")

    return 0 if fail_count == 0 else 2


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception:
        import traceback
        traceback.print_exc()
        raise SystemExit(1)
