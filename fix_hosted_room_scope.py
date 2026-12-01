"""Fix 'Room scope' sections in the hosted Supabase workspace.

This script downloads the workspace from Supabase, fixes items with Section='Room scope',
and uploads it back through WorkspaceStore.
"""
import sys
import tempfile
from pathlib import Path

import common
import supabase_store
from common import clean
from openpyxl import load_workbook
from workspace_store import WorkspaceStore, infer_category, put, Sheet


def fix_hosted_workspace():
    """Download, fix, and re-upload the hosted workspace."""
    config = supabase_store.settings()
    if not config:
        print("Error: Supabase is not configured. Check .env")
        sys.exit(1)

    print("Connecting to Supabase...")
    store = WorkspaceStore(supabase_store.SupabaseBackend(config))

    with store.lock:
        print("Downloading workspace...")
        wb, revision = store.snapshot()

        sheet = Sheet(wb["Selections"])
        fixed_count = 0
        skipped_count = 0

        print("\nScanning for 'Room scope' sections...")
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
                print(f"  Row {row}: '{item}' (Room: {room}) -> Section: {section} -> {new_section}")

                put(sheet, row, {"Section": new_section})
                fixed_count += 1

        print(f"\nFixed {fixed_count} items, skipped {skipped_count}")

        if fixed_count > 0:
            print("Saving to Supabase...")
            store.save(wb, revision, "Fix 'Room scope' sections to inferred categories")
            print("Done! Refresh your browser to see the changes.")
        else:
            print("No items needed fixing - workspace unchanged.")


if __name__ == "__main__":
    fix_hosted_workspace()
