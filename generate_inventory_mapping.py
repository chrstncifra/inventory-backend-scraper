#!/usr/bin/env python3
"""Generate an API inventory mapping JSON from previous inventory and new endpoints.

Usage examples:
  python generate_inventory_mapping.py --prev-json api_endpoints_20250918_163750.json \
      --new-json api_endpoints_20251029_173543.json --out-json mapping_20251029.json --to-excel mapping_20251029.xlsx

  # Import from Excel back to mapping JSON
  python generate_inventory_mapping.py --from-excel mapping_20251029.xlsx --out-json mapping_from_excel.json

This script expects the same endpoints structure as the sample files in the repo:
  {"generated_at": "...", "total_endpoints": N, "endpoints": [ {..}, ... ]}

The produced mapping JSON has the shape:
  {
    "generated_at": ..., "source_new_file": ..., "source_prev_file": ..., "mappings": [ ... ]
  }

Each mapping entry contains source endpoint fields plus a `mapping` object where manual mapping values can be stored.
"""
from __future__ import annotations

import argparse
import json
import os
from datetime import datetime
from typing import Any, Dict, List, Optional

import yaml
import pandas as pd


def load_json(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path: str, data: Dict[str, Any]) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def is_endpoints_file(data: Dict[str, Any]) -> bool:
    return isinstance(data.get("endpoints"), list)


def is_mapping_file(data: Dict[str, Any]) -> bool:
    return isinstance(data.get("mappings"), list)


def gen_key_from_endpoint(ep: Dict[str, Any]) -> str:
    # Use port|method|full_path as deterministic key
    port = str(ep.get("port", ""))
    method = (ep.get("method") or "").upper()
    full_path = ep.get("full_path") or ep.get("path") or ""
    return f"{port}|{method}|{full_path}"


def build_prev_map(prev_data: Dict[str, Any]) -> tuple[Dict[str, Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    """Return a mapping from keys and operation_ids to previous mapping entries, and a URL binding map.

    Returns:
        tuple containing:
        - dict mapping keys to mapping objects
        - dict mapping upstream_urls to their known field mappings (all fields)
    """
    result: Dict[str, Dict[str, Any]] = {}
    url_bindings: Dict[str, Dict[str, Any]] = {}
    
    print("\nDebug: Building previous mappings and bindings...")  # Debug output

    if is_mapping_file(prev_data):
        for m in prev_data.get("mappings", []):
            key = m.get("key")
            if key:
                result[key] = m
            # also index by operation_id when available
            op = m.get("operation_id")
            if op:
                result[f"op::{op}"] = m
            
            # Build comprehensive URL bindings map using port + URL as key
            upstream_url = m.get("full_path")
            port = m.get("port")
            method = (m.get("method") or "").upper()
            gateway_url = m.get("gateway_url")
            
            if upstream_url and port:
                # Create composite key from port, method and URL
                binding_key = f"{port}|{method}|{upstream_url}"
                
                # Store all relevant mapped fields
                binding = {
                    "gateway_url": gateway_url,
                    "name": m.get("name"),  # Gateway Name
                    "operation_id": m.get("operation_id"),
                    "description": m.get("description"),
                    "api_documentation": m.get("api_documentation"),
                    "api_yamls": m.get("api_yamls"),
                    "cloud_onprem": m.get("cloud_onprem"),
                    "type": m.get("type"),
                    "environment": m.get("environment"),
                    "tags": m.get("tags") or m.get("tags_title"),
                    "port": port,  # Include port in binding
                    "method": method,  # Include method in binding
                    "full_path": upstream_url,  # Include full path in binding
                    "mapping": {
                        "owner": m.get("mapping", {}).get("owner"),
                        "module": m.get("mapping", {}).get("module"),
                        "internal_id": m.get("mapping", {}).get("internal_id"),
                        "status": m.get("mapping", {}).get("status"),
                        "notes": m.get("mapping", {}).get("notes")
                    }
                }
                
                # Only store if we have a gateway URL or other important fields
                if gateway_url or any(
                    binding[k] for k in ["name", "description", "api_documentation", "api_yamls", "owner"]
                    if k in binding
                ):
                    url_bindings[binding_key] = binding
                    print(f"Debug: Bound '{binding_key}' to gateway URL '{gateway_url}'")  # Debug output
    elif is_endpoints_file(prev_data):
        for ep in prev_data.get("endpoints", []):
            key = gen_key_from_endpoint(ep)
            mobj = {
                "key": key,
                "port": ep.get("port"),
                "method": (ep.get("method") or "").upper(),
                "full_path": ep.get("full_path") or ep.get("path"),
                "gateway_url": ep.get("gateway_url") if isinstance(ep, dict) else None,
                "operation_id": ep.get("operation_id"),
                "name": ep.get("name"),
                "tags_title": ep.get("tags_title"),
                "mapping": {
                    "owner": "",
                    "module": "",
                    "internal_id": "",
                    "status": "unmapped",
                    "notes": "",
                },
                "matched_from_prev": True,
                "prev_key": key,
            }
            result[key] = mobj
            if ep.get("operation_id"):
                result[f"op::{ep.get('operation_id')}"] = mobj
    else:
        # Unknown structure -> empty
        pass

    return result, url_bindings


def merge(prev_map: Dict[str, Dict[str, Any]], new_endpoints: Dict[str, Any], prev_source: Optional[str] = None,
        new_source: Optional[str] = None, url_bindings: Optional[Dict[str, Dict[str, Any]]] = None,
        lifecycle_config: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    print("\nDebug: Starting merge process...")  # Debug output
    mappings: List[Dict[str, Any]] = []
    now = datetime.utcnow()
    now_str = now.isoformat()

    # lifecycle defaults
    lc = lifecycle_config or {}
    deprecation_threshold = int(lc.get("deprecation_threshold_runs", 3))
    removal_days = int(lc.get("removal_threshold_days", 90))
    auto_archive = bool(lc.get("auto_archive", False))

    seen_keys = set()

    for ep in new_endpoints.get("endpoints", []):
        key = gen_key_from_endpoint(ep)
        operation_id = ep.get("operation_id")

        mapped = None
        if key in prev_map:
            mapped = prev_map[key]
        elif operation_id and f"op::{operation_id}" in prev_map:
            mapped = prev_map[f"op::{operation_id}"]

        if mapped:
            # Prefer copying mapping fields but refresh source details
            entry = dict(mapped)  # shallow copy
            # Update fields from current endpoint
            # Merge basic runtime fields but do not overwrite user-provided mapping fields
            entry.update({
                "key": key,
                "port": ep.get("port"),
                "method": (ep.get("method") or "").upper(),
                "full_path": ep.get("full_path") or ep.get("path"),
                # operation_id: prefer existing mapped value, otherwise use discovered
                "operation_id": entry.get("operation_id") or operation_id,
                "matched_from_prev": True,
                "prev_key": mapped.get("key"),
            })
            # If mapping lacks name/tags, fill from discovered endpoint (do not overwrite existing)
            if not entry.get("name") and ep.get("name"):
                entry["name"] = ep.get("name")
            if not entry.get("tags_title") and ep.get("tags_title"):
                entry["tags_title"] = ep.get("tags_title")
            # If mapping status is missing, set default
            entry.setdefault("mapping", {"owner": "", "module": "", "internal_id": "", "status": "unmapped", "notes": ""})
            # Ensure gateway_url stays as user provided (do not set to None)
            if mapped.get("gateway_url"):
                entry["gateway_url"] = mapped.get("gateway_url")
            # lifecycle: reset missing counters for seen endpoints
            entry["first_seen"] = entry.get("first_seen") or entry.get("generated_at") or now_str
            entry["last_seen"] = now_str
            entry["missing_count"] = 0
            entry["status"] = "active"
            # mark as seen
            seen_keys.add(key)
        else:
            # Get previously mapped fields if available using port + URL as composite key
            upstream_url = ep.get("full_path") or ep.get("path")
            port = ep.get("port")
            method = (ep.get("method") or "").upper()
            
            # Create composite key for lookup
            binding_key = f"{port}|{method}|{upstream_url}"
            mapped_fields = url_bindings.get(binding_key, {}) if url_bindings else {}
            
            if mapped_fields:
                print(f"Debug: Found binding for '{binding_key}' -> gateway_url: '{mapped_fields.get('gateway_url')}'")

            # Always create a new entry for this endpoint (new discovery)
            entry = {
                "key": key,
                "port": port,
                "method": method,
                "full_path": upstream_url,
                # Initialize with default empty values
                "gateway_url": None,
                "operation_id": operation_id,
                "name": ep.get("name"),
                "tags_title": ep.get("tags_title"),
                "description": "",
                "api_documentation": "",
                "api_yamls": "",
                "cloud_onprem": "",
                "type": "",
                "environment": "",
                "tags": ep.get("tags_title"),
                "mapping": {
                    "owner": "",
                    "module": "",
                    "internal_id": "",
                    "status": "unmapped",
                    "notes": ""
                },
                "matched_from_prev": False,
                "prev_key": None
            }

            # If we have an exact mapped_fields match (same port/method/url), apply those mapped values
            if mapped_fields and (
                str(mapped_fields.get("port")) == str(port) and
                mapped_fields.get("method") == method and
                mapped_fields.get("full_path") == upstream_url
            ):
                # Update fields from previous mapping
                entry.update({
                    "gateway_url": mapped_fields.get("gateway_url"),
                    "operation_id": mapped_fields.get("operation_id") or entry["operation_id"],
                    "name": mapped_fields.get("name") or entry["name"],
                    "tags_title": mapped_fields.get("tags") or entry["tags_title"],
                    "description": mapped_fields.get("description", entry.get("description", "")),
                    "api_documentation": mapped_fields.get("api_documentation", entry.get("api_documentation", "")),
                    "api_yamls": mapped_fields.get("api_yamls", entry.get("api_yamls", "")),
                    "cloud_onprem": mapped_fields.get("cloud_onprem", entry.get("cloud_onprem", "")),
                    "type": mapped_fields.get("type", entry.get("type", "")),
                    "environment": mapped_fields.get("environment", entry.get("environment", "")),
                    "tags": mapped_fields.get("tags") or entry.get("tags"),
                    "mapping": mapped_fields.get("mapping", entry.get("mapping")),
                    "matched_from_prev": True,
                })
            # lifecycle: set first_seen/last_seen/status
            entry["first_seen"] = mapped_fields.get("first_seen") or entry.get("first_seen") or now_str
            entry["last_seen"] = now_str
            entry["missing_count"] = 0
            entry["status"] = "active"
            # mark as seen
            seen_keys.add(key)

        mappings.append(entry)

    # After processing all current endpoints, handle previously-known endpoints that were NOT seen this run
    for pm_key, pm in list(prev_map.items()):
        # skip op:: indexes
        if isinstance(pm_key, str) and pm_key.startswith("op::"):
            continue
        if pm_key in seen_keys:
            continue

        # create a copy and increment missing_count
        prev_entry = dict(pm)
        prev_entry.setdefault("missing_count", 0)
        prev_entry["missing_count"] = int(prev_entry.get("missing_count", 0)) + 1
        prev_entry["last_seen"] = prev_entry.get("last_seen") or prev_entry.get("generated_at")
        # set status depending on missing_count
        if prev_entry["missing_count"] >= deprecation_threshold:
            prev_entry["status"] = "deprecated"
            if not prev_entry.get("deprecated_at"):
                prev_entry["deprecated_at"] = now_str
            # Optionally mark removed if deprecated long enough
            if prev_entry.get("deprecated_at"):
                try:
                    dep_time = datetime.fromisoformat(prev_entry.get("deprecated_at"))
                    age_days = (now - dep_time).days
                    if age_days >= removal_days:
                        prev_entry["status"] = "removed"
                        prev_entry["removed_at"] = now_str
                except Exception:
                    # ignore parsing errors
                    pass
        else:
            prev_entry["status"] = "missing"

        mappings.append(prev_entry)

    output = {
        "generated_at": datetime.utcnow().isoformat(),
        "source_prev_file": prev_source,
        "source_new_file": new_source,
        "total_mappings": len(mappings),
        "mappings": mappings,
    }
    return output


def mapping_to_dataframe(mapping_json: Dict[str, Any]) -> pd.DataFrame:
    rows = []
    for m in mapping_json.get("mappings", []):
        row = {
            "key": m.get("key"),
            # user-preferred final columns
            "Gateway Name": m.get("name"),
            # Gateway Url is a manual field preserved in the mapping; show it if present
            "Gateway Url": m.get("gateway_url") or "",
            "Upstream url": m.get("full_path"),
            "Method": m.get("method"),
            "Port": m.get("port"),
            "Description": m.get("description", m.get("mapping", {}).get("notes", "")),
            "API Documentation": m.get("api_documentation", ""),
            "API Yamls": m.get("api_yamls", ""),
            "Owner": m.get("mapping", {}).get("owner"),
            "Cloud/OnPrem": m.get("cloud_onprem", ""),
            "Type": m.get("type", ""),
            "Environment": m.get("environment", ""),
            "Tags": m.get("tags", m.get("tags_title")),
            # internal fields kept for round-trip (not shown in public view but preserved in full JSON)
            "operation_id": m.get("operation_id"),
            # lifecycle fields
            "Status": m.get("status", ""),
            "First Seen": m.get("first_seen", ""),
            "Last Seen": m.get("last_seen", ""),
            "Missing Count": m.get("missing_count", 0),
            "Deprecated At": m.get("deprecated_at", ""),
            "Removed At": m.get("removed_at", ""),
        }
        rows.append(row)
    return pd.DataFrame(rows)


def clean_mapping_for_public(mapping_json: Dict[str, Any]) -> Dict[str, Any]:
    """Return a cleaned version of mapping_json suitable as the main team-view inventory.

    Removes internal keys used only for algorithmic matching but keeps user-facing fields.
    """
    public_mappings = []
    for m in mapping_json.get("mappings", []):
        public_mappings.append({
            "gateway_name": m.get("name"),
            "gateway_url": None,  # will be filled by caller if base_path known
            "upstream_url": m.get("full_path"),
            "method": m.get("method"),
            "port": m.get("port"),
            "description": m.get("description", m.get("mapping", {}).get("notes", "")),
            "api_documentation": m.get("api_documentation", ""),
            "api_yamls": m.get("api_yamls", ""),
            "owner": m.get("mapping", {}).get("owner", ""),
            "cloud_onprem": m.get("cloud_onprem", ""),
            "type": m.get("type", ""),
            "environment": m.get("environment", ""),
            "tags": m.get("tags", m.get("tags_title")),
        })

    # try to build gateway_url using config.yaml
    base_path = None
    try:
        with open("config.yaml", "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
            base_path = cfg.get("api", {}).get("base_path")
    except Exception:
        base_path = None

    if base_path:
        # If base_path is set we do not auto-fill gateway_url because
        # gateway_url is intended to be a manual mapping. Leave gateway_url
        # blank for manual population to preserve your workflow.
        pass

    return {
        "generated_at": mapping_json.get("generated_at"),
        "source_prev_file": mapping_json.get("source_prev_file"),
        "source_new_file": mapping_json.get("source_new_file"),
        "total_endpoints": len(public_mappings),
        "endpoints": public_mappings,
    }


def dataframe_to_mapping(df: pd.DataFrame) -> Dict[str, Any]:
    mappings = []
    for _, r in df.fillna("").iterrows():
        m = {
            "key": str(r.get("key")),
            "port": int(r.get("Port")) if r.get("Port") not in (None, "") else (int(r.get("port")) if r.get("port") not in (None, "") else None),
            "method": (r.get("Method") or r.get("method") or "").upper(),
            "full_path": r.get("Upstream url") or r.get("full_path"),
            "operation_id": r.get("operation_id"),
            # Make sure we capture Gateway URL from Excel
            "gateway_url": r.get("Gateway Url", "").strip() or None,  # Convert empty string to None
            "name": r.get("Gateway Name") or r.get("name"),
            "tags_title": r.get("Tags") or r.get("tags_title"),
            "description": r.get("Description", ""),
            "api_documentation": r.get("API Documentation", ""),
            "api_yamls": r.get("API Yamls", ""),
            "cloud_onprem": r.get("Cloud/OnPrem", ""),
            "type": r.get("Type", ""),
            "environment": r.get("Environment", ""),
            "mapping": {
                "owner": r.get("Owner", "") or r.get("mapping_owner", ""),
                "module": r.get("mapping_module", ""),
                "internal_id": r.get("mapping_internal_id", ""),
                "status": r.get("mapping_status", "unmapped"),
                "notes": r.get("Description", r.get("mapping_notes", "")),
            },
            # lifecycle fields imported from Excel when present
            "status": r.get("Status") or r.get("status"),
            "first_seen": r.get("First Seen") or r.get("first_seen"),
            "last_seen": r.get("Last Seen") or r.get("last_seen"),
            "missing_count": int(r.get("Missing Count") or r.get("missing_count") or 0),
            "deprecated_at": r.get("Deprecated At") or r.get("deprecated_at"),
            "removed_at": r.get("Removed At") or r.get("removed_at"),
            "matched_from_prev": bool(r.get("matched_from_prev")),
            "prev_key": r.get("prev_key"),
        }
        mappings.append(m)
    return {
        "generated_at": datetime.utcnow().isoformat(),
        "total_mappings": len(mappings),
        "mappings": mappings,
    }


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Generate API inventory mapping JSON and Excel conversions")
    p.add_argument("--prev-json", help="Previous inventory/mapping JSON file (optional)")
    p.add_argument("--new-json", help="New endpoints JSON file (required when not using --from-excel)")
    p.add_argument("--out-json", default="api_inventory_mapping.json", help="Output mapping JSON file")
    p.add_argument("--to-excel", help="Also write an Excel file (path) from the produced mapping")
    p.add_argument("--from-excel", help="Import mapping from Excel and write JSON (skips endpoint merge)")
    p.add_argument("--public-json", help="Write a cleaned public JSON inventory (no internal fields)")
    return p.parse_args()


def main() -> None:
    args = parse_args()

    if args.from_excel:
        df = pd.read_excel(args.from_excel)
        mapping_json = dataframe_to_mapping(df)
        write_json(args.out_json, mapping_json)
        print(f"Wrote mapping JSON from Excel -> {args.out_json}")
        return

    if not args.new_json:
        raise SystemExit("--new-json is required unless --from-excel is used")

    new_data = load_json(args.new_json)
    prev_map = {}
    prev_source = None
    prev_map = {}
    url_bindings = {}
    if args.prev_json and os.path.exists(args.prev_json):
        prev_data = load_json(args.prev_json)
        prev_map, url_bindings = build_prev_map(prev_data)
        prev_source = args.prev_json

    # Load lifecycle config from config.yaml (optional)
    lifecycle_cfg: Dict[str, Any] = {}
    try:
        with open("config.yaml", "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f) or {}
            lifecycle_cfg = cfg.get("lifecycle", {}) or {}
    except Exception:
        lifecycle_cfg = {}

    merged = merge(prev_map, new_data, prev_source=prev_source, new_source=args.new_json, url_bindings=url_bindings, lifecycle_config=lifecycle_cfg)
    write_json(args.out_json, merged)
    print(f"Wrote mapping JSON -> {args.out_json} (total mappings: {merged.get('total_mappings')})")

    if args.to_excel:
        df = mapping_to_dataframe(merged)
        df.to_excel(args.to_excel, index=False)
        print(f"Wrote Excel -> {args.to_excel}")

    if args.public_json:
        public = clean_mapping_for_public(merged)
        write_json(args.public_json, public)
        print(f"Wrote cleaned public JSON -> {args.public_json}")


if __name__ == "__main__":
    main()
