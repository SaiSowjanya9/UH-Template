"""Inspect Section values in the workspace to understand the data."""
from pathlib import Path

from openpyxl import load_workbook

import common
from common import clean
from workspace_store import Sheet


workspace = Path.cwd() / "UH_Homes_Selections_Tracker.xlsx"
print(f"Loading workspace: {workspace}")

wb = load_workbook(workspace)
sheet = Sheet(wb["Selections"])

# Get all unique Section values
sections = {}
for row, data in sheet.rows():
    section = clean(data.get("Section"))
    item = clean(data.get("Item"))
    room = clean(data.get("Room / Area"))

    if section not in sections:
        sections[section] = []
    sections[section].append((room, item))

print("\n=== All Section values found ===")
for section, items in sorted(sections.items()):
    print(f"\nSection: '{section}' ({len(items)} items)")
    # Show first 5 items as examples
    for room, item in items[:5]:
        print(f"  - {room}: {item}")
    if len(items) > 5:
        print(f"  ... and {len(items) - 5} more")
