"""Discovery-before-extraction and independent workbook structure/coverage auditor (T02 / R07-R09).
Strictly read-only on source DATA workbooks."""
from __future__ import annotations

import datetime
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET

from nmdc_profiler.core import infer_path_projects
from nmdc_profiler.ooxml import parse_core_properties
from nmdc_profiler.selection import register_version_key

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
EXCEL_EXTS = {".xlsx", ".xlsm", ".xlsb", ".xls"}
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _extract_core_modified(path: Path) -> tuple[str, str]:
    """Prefer trustworthy OOXML core.xml modified date; fall back to filesystem mtime with explicit source label."""
    try:
        with zipfile.ZipFile(path, "r") as zf:
            core = parse_core_properties(zf)
            if core["timestamp_reliable"] and core["modified"]:
                return str(core["modified"]), "WORKBOOK_METADATA"
    except Exception:
        pass
    try:
        ts = path.stat().st_mtime
        iso = datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        return iso, "FILESYSTEM_FALLBACK"
    except OSError:
        return "", "UNAVAILABLE"


def _inspect_readability(path: Path) -> tuple[str, str]:
    """Read-only check for encrypted, corrupt, or unreadable workbooks."""
    if path.suffix.lower() in {".xls", ".xlsb"}:
        return "UNSUPPORTED_FORMAT", "Binary Excel files cannot be scanned. Save a separate XLSX or XLSM copy."
    try:
        with path.open("rb") as fh:
            head = fh.read(8)
    except OSError as exc:
        return "UNREADABLE", f"Cannot read file: {exc}"
    if head.startswith(OLE2_MAGIC):
        if path.suffix.lower() in (".xlsx", ".xlsm"):
            return "ENCRYPTED_OR_PROTECTED", "Workbook is encrypted or password-protected (OLE2 container)."
        return "LEGACY_BINARY", "Legacy binary Excel format (.xls); verify parser compatibility."
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            with zipfile.ZipFile(path, "r") as zf:
                if "xl/workbook.xml" not in zf.namelist():
                    return "UNREADABLE", "Archive is missing xl/workbook.xml."
        except zipfile.BadZipFile:
            return "UNREADABLE", "Corrupt or non-OOXML workbook archive."
    return "READABLE", ""


def _infer_project_and_group(rel_posix: str) -> tuple[str, str]:
    parts = rel_posix.split("/")
    group = "UNCLASSIFIED"
    for p in parts[:-1]:
        up = p.upper()
        if "METHOD" in up:
            group = "METHODS"
            break
        if "TECH" in up:
            group = "TECH"
            break
    projects = infer_path_projects(Path(rel_posix).name)
    return "+".join(projects) or "UNKNOWN", group


def discover_sources(
    roots: list[dict],
    approved_records: list[dict] | None = None,
    owner_exclusions: dict[str, dict] | None = None,
) -> dict:
    """Discover workbooks across enabled source roots before extraction (R07). Read-only."""
    approved_counts = Counter(str(r.get("Source File", "")) for r in (approved_records or []))
    exclusions = owner_exclusions or {}
    items: list[dict] = []

    from nmdc_profiler.source_scope import root_namespace
    enabled_index = 0
    for root_entry in roots:
        if not root_entry.get("enabled", True):
            continue
        root_path = Path(root_entry["path"])
        prefix = "" if enabled_index == 0 else root_namespace(root_path) + "/"
        enabled_index += 1
        if not root_path.is_dir():
            items.append({
                "id": f"unavail::{root_entry['path']}",
                "filename": root_path.name,
                "relative_path": root_entry["path"],
                "source_root": root_entry["path"],
                "project": "UNKNOWN",
                "group": "UNCLASSIFIED",
                "modified": "",
                "modified_source": "UNAVAILABLE",
                "status": "SOURCE_UNAVAILABLE",
                "reason": "Configured source folder is currently unavailable (not treated as deleted).",
                "included": False,
                "approved_rows": 0,
                "explicit_remove": False,
            })
            continue
        for wb in sorted(root_path.rglob("*")):
            if not wb.is_file() or wb.suffix.lower() not in EXCEL_EXTS:
                continue
            original_rel = wb.relative_to(root_path).as_posix()
            rel = prefix + original_rel
            if wb.name.startswith("~$"):
                items.append({
                    "id": f"{root_entry['id']}::{rel}",
                    "filename": wb.name,
                    "relative_path": rel,
                    "source_root": str(root_path),
                    "project": "UNKNOWN",
                    "group": "UNCLASSIFIED",
                    "modified": "",
                    "modified_source": "SKIPPED",
                    "status": "EXCLUDED_TEMP",
                    "reason": "Temporary Excel lock file (~$*).",
                    "included": False,
                    "approved_rows": approved_counts.get(rel, 0),
                    "explicit_remove": False,
                })
                continue
            project, group = _infer_project_and_group(original_rel)
            modified, mod_src = _extract_core_modified(wb)
            read_status, read_reason = _inspect_readability(wb)
            excl = exclusions.get(rel.casefold()) or exclusions.get(rel)
            status = "READY"
            reason = read_reason
            included = True
            if read_status != "READABLE":
                status = read_status
                included = False
            elif excl and excl.get("excluded"):
                status = "OWNER_EXCLUDED"
                reason = excl.get("note", "Excluded by owner scope.")
                included = False
            items.append({
                "id": f"{root_entry['id']}::{rel}",
                "filename": wb.name,
                "relative_path": rel,
                "source_root": str(root_path),
                "project": project,
                "group": group,
                "modified": modified,
                "modified_source": mod_src,
                "status": status,
                "reason": reason,
                "included": included,
                "approved_rows": approved_counts.get(rel, 0),
                "explicit_remove": False,
                "_logical_key": root_entry["id"] + "::" + register_version_key(rel),
            })

    # Apply newest-only deduplication within confirmed logical register groups (never conflating distinct registers).
    by_logical: dict[str, list[dict]] = defaultdict(list)
    for item in items:
        # Match the runtime order. Owner exclusion of a newer version must
        # never make its older predecessor eligible for extraction.
        if item["status"] in {"READY", "OWNER_EXCLUDED"} and "_logical_key" in item:
            by_logical[item["_logical_key"]].append(item)
    for group_items in by_logical.values():
        if len(group_items) <= 1:
            continue
        if any(row["modified_source"] != "WORKBOOK_METADATA" for row in group_items):
            for row in group_items:
                if row["status"] == "READY":
                    row.update(status="REVIEW_REQUIRED", included=False,
                               reason="Version group has incomplete trustworthy modified timestamps.")
            continue
        group_items.sort(key=lambda x: (x["modified"] or "", x["relative_path"]), reverse=True)
        newest = group_items[0]
        for older in group_items[1:]:
            if older["status"] == "OWNER_EXCLUDED":
                continue
            older["status"] = "EXCLUDED_SUPERSEDED"
            older["included"] = False
            older["reason"] = f"Superseded by newer logical register version: {newest['relative_path']} ({newest['modified'] or 'unknown date'})."

    for item in items:
        item.pop("_logical_key", None)

    return {
        "discovered": len(items),
        "ready": sum(1 for i in items if i["status"] == "READY"),
        "unreadable": sum(1 for i in items if i["status"] in ("ENCRYPTED_OR_PROTECTED", "UNREADABLE", "SOURCE_UNAVAILABLE", "UNSUPPORTED_FORMAT")),
        "excluded": sum(1 for i in items if i["status"].startswith("EXCLUDED_") or i["status"] == "OWNER_EXCLUDED"),
        "files": items,
    }


def audit_workbook_coverage(workbook_path: Path, relative_path: str, extracted_rows: list[dict]) -> dict:
    """Independently inventory workbook worksheets, non-empty rows, and merged ranges vs extracted rows (R08-R09).
    Never falsely claims completeness when workbook structure is unreadable or unknown."""
    read_status, read_reason = _inspect_readability(workbook_path)
    if read_status != "READABLE":
        return {
            "source_file": relative_path,
            "coverage_status": "UNREADABLE",
            "worksheets": [],
            "extracted_rows": len(extracted_rows),
            "non_empty_rows": None,
            "unaccounted_rows": None,
            "flags": [{
                "issue_category": "EXTRACTION",
                "Flag Level": "BLOCKING",
                "Flag Code": read_status,
                "Source File": relative_path,
                "Worksheet Name": "",
                "Source Row": "",
                "Source Cell": "",
                "Expected": "Readable OOXML workbook",
                "Actual": read_reason,
                "Affected Count": "UNKNOWN",
                "Plain-English Problem": read_reason,
                "Recommended User Action": "Provide an unencrypted/readable copy or exclude this workbook from scope.",
            }],
        }

    extracted_by_sheet: dict[str, set[int]] = defaultdict(set)
    for row in extracted_rows:
        if str(row.get("Source File", "")) == relative_path:
            sheet = str(row.get("Source Sheet", ""))
            try:
                rnum = int(row.get("Source Row", 0))
            except (TypeError, ValueError):
                rnum = 0
            if rnum > 0:
                extracted_by_sheet[sheet].add(rnum)

    sheets_report: list[dict] = []
    flags: list[dict] = []
    total_non_empty = 0
    total_unaccounted = 0

    try:
        with zipfile.ZipFile(workbook_path, "r") as zf:
            wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
            rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map = {el.attrib.get("Id", ""): el.attrib.get("Target", "") for el in rels_xml}

            for sheet_el in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
                name = sheet_el.attrib.get("name", "")
                rid = sheet_el.attrib.get(f"{{{NS_REL}}}id", "")
                target = rel_map.get(rid, "").lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                if target not in zf.namelist():
                    sheets_report.append({
                        "worksheet": name,
                        "non_empty_rows": 0,
                        "merged_ranges": 0,
                        "extracted_rows": len(extracted_by_sheet.get(name, set())),
                        "unaccounted_rows": None,
                        "status": "UNKNOWN",
                    })
                    flags.append({
                        "issue_category": "EXTRACTION", "Flag Level": "BLOCKING",
                        "Flag Code": "WORKSHEET_STRUCTURE_UNKNOWN", "Source File": relative_path,
                        "Worksheet Name": name, "Source Row": "", "Source Cell": "",
                        "Expected": "Readable worksheet XML", "Actual": "Worksheet relationship target missing",
                        "Affected Count": "UNKNOWN",
                        "Plain-English Problem": f"Worksheet '{name}' could not be inspected.",
                        "Recommended User Action": "Report parser issue and inspect the source structure.",
                    })
                    continue
                ws_xml = ET.fromstring(zf.read(target))
                merges = ws_xml.findall(f".//{{{NS_MAIN}}}mergeCell")
                non_empty_row_nums: list[int] = []
                for row_el in ws_xml.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                    r_idx = int(row_el.attrib.get("r", "0") or 0)
                    has_val = any(
                        (c.find(f"{{{NS_MAIN}}}v") is not None and (c.find(f"{{{NS_MAIN}}}v").text or "").strip())
                        or (c.find(f"{{{NS_MAIN}}}is") is not None)
                        for c in row_el.findall(f"{{{NS_MAIN}}}c")
                    )
                    if has_val and r_idx > 0:
                        non_empty_row_nums.append(r_idx)

                # First non-empty row is treated as structural header; remaining non-empty rows should be accounted for.
                data_rows = non_empty_row_nums[1:] if len(non_empty_row_nums) > 1 else []
                extracted_set = extracted_by_sheet.get(name, set())
                unaccounted = [r for r in data_rows if r not in extracted_set]
                total_non_empty += len(data_rows)
                total_unaccounted += len(unaccounted)

                sheet_status = "ROW_COVERAGE_ONLY" if not unaccounted else ("PARTIAL" if extracted_set else "SKIPPED_OR_UNKNOWN")
                sheets_report.append({
                    "worksheet": name,
                    "non_empty_rows": len(data_rows),
                    "merged_ranges": len(merges),
                    "extracted_rows": len(extracted_set),
                    "unaccounted_rows": len(unaccounted),
                    "sample_unaccounted": unaccounted[:10],
                    "status": sheet_status,
                })
                if unaccounted:
                    flags.append({
                        "issue_category": "EXTRACTION",
                        "Flag Level": "REVIEW" if extracted_set else "BLOCKING",
                        "Flag Code": "SKIPPED_ROWS" if extracted_set else "UNEXTRACTED_WORKSHEET",
                        "Source File": relative_path,
                        "Worksheet Name": name,
                        "Source Row": str(unaccounted[0]),
                        "Source Cell": f"A{unaccounted[0]}",
                        "Expected": f"{len(data_rows)} non-empty data row(s) accounted for",
                        "Actual": f"{len(extracted_set)} extracted, {len(unaccounted)} unaccounted (first row {unaccounted[0]})",
                        "Affected Count": len(unaccounted),
                        "Plain-English Problem": f"Worksheet '{name}' has {len(unaccounted)} non-empty row(s) not accounted for in extraction.",
                        "Recommended User Action": "Inspect worksheet layout or generate a Parser Fix Report.",
                    })
    except Exception as exc:
        return {
            "source_file": relative_path,
            "coverage_status": "UNKNOWN",
            "worksheets": sheets_report,
            "extracted_rows": len(extracted_rows),
            "non_empty_rows": None,
            "unaccounted_rows": None,
            "flags": [{
                "issue_category": "EXTRACTION",
                "Flag Level": "BLOCKING",
                "Flag Code": "COVERAGE_AUDIT_ERROR",
                "Source File": relative_path,
                "Worksheet Name": "",
                "Source Row": "",
                "Source Cell": "",
                "Expected": "Complete worksheet structural inventory",
                "Actual": str(exc),
                "Affected Count": "UNKNOWN",
                "Plain-English Problem": f"Could not verify workbook structure: {exc}",
                "Recommended User Action": "Inspect workbook or report parser issue.",
            }],
        }

    # Row presence is not proof of correct column values, revision/event
    # extraction, or intentional structural/exclusion semantics.
    unknown = not sheets_report or any(sheet["status"] == "UNKNOWN" for sheet in sheets_report)
    overall = ("UNKNOWN" if unknown else
               "ROW_COVERAGE_ONLY" if total_unaccounted == 0 else
               "PARTIAL" if extracted_rows else "UNKNOWN")
    return {
        "source_file": relative_path,
        "coverage_status": overall,
        "worksheets": sheets_report,
        "extracted_rows": len(extracted_rows),
        "non_empty_rows": total_non_empty,
        "unaccounted_rows": total_unaccounted,
        "flags": flags,
    }
