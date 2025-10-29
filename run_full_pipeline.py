#!/usr/bin/env python3
"""Python wrapper to run the full discovery -> mapping pipeline.

Steps performed:
  1. Import existing Excel mappings (if any) to preserve manual edits
    2. Run api_automation.py to discover endpoints
  3. Load newest endpoints and previous mappings
  4. Generate new mapping, preserving all mapped fields
  5. Export full JSON, public JSON, and Excel for editing

Usage:
    python run_full_pipeline.py            # runs discovery then merge (always attempts discovery)

This script calls the existing scripts as subprocesses to keep isolation.
"""
from __future__ import annotations

import argparse
import glob
import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional


def find_newest(pattern: str = "api_endpoints_*.json") -> list[str]:
    files = glob.glob(pattern)
    files = [f for f in files if os.path.isfile(f)]
    files.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return files


def pick_prev(candidates: list[str]) -> Optional[str]:
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


def run_cmd(cmd: list[str], description: str = "") -> int:
    """Run command with optional description."""
    if description:
        print(f"\n=== {description} ===")
    print("Running:", " ".join(cmd))
    p = subprocess.run(cmd)
    return p.returncode


def generate_timestamp() -> str:
    """Generate timestamp string for filenames."""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def import_excel_mappings(excel_path: Path, imported_json: Path) -> Optional[str]:
    """Import Excel mappings to JSON if Excel exists and is newer than imported JSON."""
    if not excel_path.exists():
        return None
        
    try:
        excel_mtime = excel_path.stat().st_mtime
        if imported_json.exists() and imported_json.stat().st_mtime >= excel_mtime:
            print(f"Found existing imported mapping '{imported_json}' newer than Excel; using it.")
            return str(imported_json)
            
        print(f"Found Excel '{excel_path}'. Importing to '{imported_json}' to preserve mappings...")
        rc = run_cmd(
            [sys.executable, "generate_inventory_mapping.py", 
             "--from-excel", str(excel_path), 
             "--out-json", str(imported_json)],
            "Importing Excel mappings"
        )
        if rc == 0 and imported_json.exists():
            print(f"Successfully imported Excel -> {imported_json}")
            return str(imported_json)
        else:
            print("Excel import failed (file may be open). Will use previous mapping JSON.")
            return None
            
    except PermissionError:
        print("Permission error accessing Excel. Close Excel and retry.")
        return None


def main() -> int:
    parser = argparse.ArgumentParser(description="Run full pipeline (discovery -> mapping)")
    parser.add_argument("--api-script", default="api_automation.py",
                       help="Path to api_automation.py")
    parser.add_argument("--merge-script", default="generate_inventory_mapping.py",
                       help="Path to generate_inventory_mapping.py")
    args = parser.parse_args()

    timestamp = generate_timestamp()
    cwd = Path.cwd()
    
    # Step 1: Import existing Excel mappings if any
    public_excel = Path("api_inventory_mapping_public.xlsx")
    imported_prev = Path("api_inventory_mapping_from_excel.json")
    prev_from_excel = import_excel_mappings(public_excel, imported_prev)

    # Step 2: Always attempt API discovery (if script exists) to detect new endpoints
    if not Path(args.api_script).exists():
        print(f"API discovery script not found: {args.api_script}. Continuing with existing endpoint JSON files if any.")
    else:
        rc = run_cmd(
            [sys.executable, args.api_script],
            "Running API Discovery"
        )
        if rc != 0:
            print(f"api_automation.py exited with code {rc}. Continuing - recent endpoint JSON files (if any) will be used.")

    # Step 3: Find newest endpoints JSON
    endpoints = find_newest()
    if not endpoints:
        print("No api_endpoints_*.json found. Ensure discovery worked or place endpoints JSON here.")
        return 2

    new = endpoints[0]
    print(f"\nUsing new endpoints from: {new}")

    # Step 4: Determine previous mapping to use
    prev_candidates = [
        # Prefer Excel-imported mappings first
        str(imported_prev) if prev_from_excel else None,
        "api_inventory_mapping_full.json",
        "api_inventory_mapping_base.json",
    ]
    prev = pick_prev([p for p in prev_candidates if p])  # Filter out None
    
    if not prev:
        # Fallback to older endpoints snapshot
        if len(endpoints) >= 2:
            prev = endpoints[1]
            print(f"No prior mapping found; using previous endpoints snapshot: {prev}")
        else:
            prev = new
            print("No prior mapping found; using newest endpoints (no history preserved).")
    else:
        print(f"Using previous mapping from: {prev}")

    # Step 5: Generate new mapping with timestamp
    # Create a history folder named by timestamp to avoid clutter in repository root
    history_dir = Path("history") / timestamp
    history_dir.mkdir(parents=True, exist_ok=True)

    out_full = str(history_dir / f"api_inventory_mapping_full_{timestamp}.json")
    out_public = str(history_dir / f"api_inventory_mapping_public_{timestamp}.json")
    out_excel = str(history_dir / f"api_inventory_mapping_public_{timestamp}.xlsx")

    if not Path(args.merge_script).exists():
        print(f"Merge script not found: {args.merge_script}")
        return 1

    print("\n=== Generating New Mapping ===")
    print(f"Input:  {new}")
    print(f"Previous: {prev}")
    print(f"Output Full: {out_full}")
    print(f"Output Public: {out_public}")
    print(f"Output Excel: {out_excel}")

    cmd = [
        sys.executable, args.merge_script,
        "--prev-json", str(prev),
        "--new-json", str(new),
        "--out-json", out_full,
        "--public-json", out_public,
        "--to-excel", out_excel
    ]
    rc = run_cmd(cmd)
    if rc != 0:
        print(f"generate_inventory_mapping.py failed with code {rc}")
        return rc

    # Sync "latest" files without timestamp
    print("\n=== Syncing Latest Files ===")
    latest_files = [
        (out_full, "api_inventory_mapping_full.json", "Full mapping"),
        (out_public, "api_inventory_mapping_public.json", "Public mapping"),
        (out_excel, "api_inventory_mapping_public.xlsx", "Public Excel")
    ]
    
    for src, dst, desc in latest_files:
        try:
            # Create backup of current latest if it exists
            if os.path.exists(dst):
                backup = f"{dst}.backup"
                if os.path.exists(backup):
                    os.remove(backup)
                os.rename(dst, backup)
                print(f"Created backup: {backup}")
            
            # Copy new file as latest
            import shutil
            shutil.copy2(src, dst)
            print(f"Updated {desc}: {dst} -> synced with {src}")
            
        except Exception as e:
            print(f"Warning: Failed to update {desc} {dst}: {e}")
            # Try to restore backup if copy failed
            backup = f"{dst}.backup"
            if os.path.exists(backup):
                try:
                    shutil.copy2(backup, dst)
                    print(f"Restored previous version from backup: {backup}")
                except Exception as be:
                    print(f"Failed to restore backup: {be}")
                    
    # Clean up old backups after successful sync
    for _, dst, _ in latest_files:
        backup = f"{dst}.backup"
        if os.path.exists(backup):
            try:
                os.remove(backup)
            except Exception as e:
                print(f"Warning: Could not clean up backup {backup}: {e}")

    print("\n=== Pipeline Complete ===")
    print("Generated timestamped files (for history):")
    print(f"  Full mapping JSON: {out_full}")
    print(f"  Public JSON:      {out_public}")
    print(f"  Public Excel:     {out_excel}")
    
    print("\nMain working files (always up-to-date):")
    print("  api_inventory_mapping_full.json")
    print("  api_inventory_mapping_public.json")
    print("  api_inventory_mapping_public.xlsx")
    
    print("\nNext Steps:")
    print("1. Open api_inventory_mapping_public.xlsx")
    print("2. Fill in Gateway URLs and other fields for new endpoints")
    print("3. Save Excel and run pipeline again to apply your changes")
    
    print("\nNote: Both timestamped and current versions are kept:")
    print("- Timestamped files (with date) -> for history/tracking")
    print("- Current files (without date) -> always show latest state")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
