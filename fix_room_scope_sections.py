"""Fix items that have 'Room scope' as their Section by inferring the correct category.

This script reads the workspace, finds all Selections rows where Section is 'Room scope',
and updates them to the correct category based on the item name using infer_category.
"""
import sys
from pathlib import Path

from openpyxl import load_workbook

import common
from common import clean
from workspace_store import infer_category, put, Sheet


def fix_room_scope_sections(workspace_path):
    """Update all items with Section='Room scope' to inferred categories."""
    print(f"Loading workspace: {workspace_path}")
    wb = load_workbook(workspace_path)

    if "Selections" not in wb:
        print("Error: Selections sheet not found in workspace")
        return

    sheet = Sheet(wb["Selections"])
    fixed_count = 0
    skipped_count = 0

    for row, data in sheet.rows():
        section = clean(data.get("Section"))
        if section == "Room scope":
            item = clean(data.get("Item"))
            room = clean(data.get("Room / Area"))

            if not item:
                print(f"  Row {row}: Skipping - no item name")
                skipped_count += 1
                continue

            new_section = infer_category(room, item)
            print(f"  Row {row}: '{item}' (Room: {room}) → Section: {section} → {new_section}")

            put(sheet, row, {"Section": new_section})
            fixed_count += 1

    print(f"\nFixed {fixed_count} items, skipped {skipped_count}")

    if fixed_count > 0:
        backup_path = workspace_path.with_suffix(".xlsx.backup")
        print(f"Creating backup: {backup_path}")
        workspace_path.rename(backup_path)

        print(f"Saving updated workspace: {workspace_path}")
        wb.save(workspace_path)
        print("Done!")
    else:
        print("No items needed fixing - workspace unchanged.")


if __name__ == "__main__":
    # Default to the workspace in the current directory
    workspace = Path.cwd() / "UH_Homes_Selections_Tracker.xlsx"

    if not workspace.exists():
        print(f"Workspace not found: {workspace}")
        print("Usage: python fix_room_scope_sections.py [workspace_path]")
        sys.exit(1)

    fix_room_scope_sections(workspace)
