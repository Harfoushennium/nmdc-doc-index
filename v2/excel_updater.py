"""Safe existing-workbook inspector and key-preserving updater (RC-NMDC-UX-001 R22-R23, C04).

Uses stdlib zipfile + xml.etree.ElementTree for reading existing OOXML workbooks and
xlsxwriter for generating validated macro-free output (zero extra runtime dependencies).
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

import xlsxwriter

from v2 import excel_multisheet, workbook_patch

MANAGED_SHEETS = {
    "INDEX": ("NMDC_INDEX", "Global_Document_Key", "index_rows", "index_fields"),
    "REVISION HISTORY": ("NMDC_REVISION_HISTORY", "Revision_Key", "revision_rows", "revision_fields"),
    "TRANSACTION HISTORY": ("NMDC_TRANSACTION_HISTORY", "Event_Key", "transaction_rows", "transaction_fields"),
}

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _col_letters_to_index(ref: str) -> int:
    m = re.match(r"([A-Za-z]+)", ref or "")
    if not m:
        return 0
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _read_ooxml_sheets(path: Path | io.BytesIO) -> dict[str, list[list[Any]]]:
    """Read all worksheet grids from an .xlsx/.xlsm archive using stdlib XML parsing."""
    with zipfile.ZipFile(path, "r") as zf:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst.findall(f"{{{_NS_MAIN}}}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{_NS_MAIN}}}t")))

        rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in zf.namelist():
            rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rel_root.findall(f"{{{_NS_PKG_REL}}}Relationship"):
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                rels[rid] = target

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: dict[str, list[list[Any]]] = {}
        for sh in wb_root.findall(f".//{{{_NS_MAIN}}}sheet"):
            name = sh.attrib.get("name", "")
            rid = sh.attrib.get(f"{{{_NS_REL}}}id", "")
            target = rels.get(rid, "")
            if not target or target not in zf.namelist():
                continue
            ws_root = ET.fromstring(zf.read(target))
            rows: list[list[Any]] = []
            for r_elem in ws_root.findall(f".//{{{_NS_MAIN}}}sheetData/{{{_NS_MAIN}}}row"):
                row_map: dict[int, Any] = {}
                max_c = -1
                for c_elem in r_elem.findall(f"{{{_NS_MAIN}}}c"):
                    c_idx = _col_letters_to_index(c_elem.attrib.get("r", ""))
                    if c_idx > max_c:
                        max_c = c_idx
                    ctype = c_elem.attrib.get("t", "")
                    val: Any = ""
                    if ctype == "s":
                        v_el = c_elem.find(f"{{{_NS_MAIN}}}v")
                        if v_el is not None and v_el.text is not None:
                            s_idx = int(v_el.text)
                            val = shared[s_idx] if 0 <= s_idx < len(shared) else ""
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c_elem.iter(f"{{{_NS_MAIN}}}t"))
                    elif ctype == "str":
                        v_el = c_elem.find(f"{{{_NS_MAIN}}}v")
                        val = v_el.text if v_el is not None and v_el.text is not None else ""
                    elif ctype == "b":
                        v_el = c_elem.find(f"{{{_NS_MAIN}}}v")
                        val = v_el is not None and v_el.text == "1"
                    else:
                        v_el = c_elem.find(f"{{{_NS_MAIN}}}v")
                        if v_el is not None and v_el.text is not None:
                            txt = v_el.text
                            try:
                                val = int(txt) if txt.isdigit() else float(txt)
                            except ValueError:
                                val = txt
                    row_map[c_idx] = val
                rows.append([row_map.get(i, "") for i in range(max_c + 1)] if max_c >= 0 else [])
            sheets[name] = rows
    return sheets


def inspect_target_workbook(target_path: str | Path) -> dict[str, Any]:
    """Inspect an existing workbook read-only and classify update compatibility."""
    p = Path(target_path).resolve()
    if not p.is_file():
        return {"path": str(p), "exists": False, "status": "UNSUPPORTED", "reason": "Target workbook does not exist."}
    ext = p.suffix.lower()
    if ext not in (".xlsx", ".xlsm"):
        return {"path": str(p), "exists": True, "status": "UNSUPPORTED", "reason": f"Unsupported extension {ext}; only .xlsx/.xlsm are recognized."}

    try:
        with zipfile.ZipFile(p, "r") as zf:
            if zf.testzip() is not None:
                return {"path": str(p), "exists": True, "status": "UNSUPPORTED", "reason": "Target workbook ZIP archive is corrupted."}
            names = set(zf.namelist())
    except (zipfile.BadZipFile, OSError) as exc:
        return {"path": str(p), "exists": True, "status": "UNSUPPORTED", "reason": f"Target workbook cannot be opened as OOXML: {exc}"}

    has_macros = ext == ".xlsm" or any("vbaProject" in n for n in names)
    has_activex = any(n.startswith("xl/activeX/") for n in names)
    has_pivots = any(n.startswith("xl/pivotTables/") for n in names)

    try:
        sheets = _read_ooxml_sheets(p)
    except Exception as exc:
        return {"path": str(p), "exists": True, "status": "UNSUPPORTED", "reason": f"Unable to parse workbook XML: {exc}"}

    managed_found: list[str] = []
    user_columns: dict[str, list[str]] = {}
    unrelated_sheets: list[str] = []
    for sname, grid in sheets.items():
        if sname in MANAGED_SHEETS:
            headers = [str(v).strip() if v is not None else "" for v in (grid[0] if grid else [])]
            _, key_col, _, _ = MANAGED_SHEETS[sname]
            if key_col in headers:
                managed_found.append(sname)
                base_set = set(
                    excel_multisheet.INDEX_BASE_FIELDS
                    if sname == "INDEX"
                    else excel_multisheet.REVISION_BASE_FIELDS
                    if sname == "REVISION HISTORY"
                    else excel_multisheet.TRANSACTION_BASE_FIELDS
                )
                extras = [h for h in headers if h and h not in base_set]
                if extras:
                    user_columns[sname] = extras
        elif sname not in ("DOCUMENT EXPLORER", "ARCHIVED_USER_NOTES"):
            unrelated_sheets.append(sname)

    if has_macros or has_activex or has_pivots:
        reasons = []
        if has_macros:
            reasons.append("contains VBA macros (.xlsm/vbaProject)")
        if has_activex:
            reasons.append("contains ActiveX controls")
        if has_pivots:
            reasons.append("contains PivotTables")
        return {
            "path": str(p),
            "exists": True,
            "status": "VERSIONED_COPY_REQUIRED",
            "reason": "In-place overwrite blocked (" + ", ".join(reasons) + "); generate a safe versioned .xlsx copy instead.",
            "has_macros": has_macros,
            "has_activex": has_activex,
            "has_pivots": has_pivots,
            "managed_sheets": managed_found,
            "user_columns": user_columns,
            "unrelated_sheets": unrelated_sheets,
        }

    if not managed_found:
        return {
            "path": str(p),
            "exists": True,
            "status": "UNSUPPORTED",
            "reason": "Workbook has no compatible NMDC managed sheets with canonical key columns.",
            "has_macros": False,
            "has_activex": False,
            "has_pivots": False,
            "managed_sheets": [],
            "user_columns": {},
            "unrelated_sheets": unrelated_sheets,
        }

    return {
        "path": str(p),
        "exists": True,
        "status": "VERSIONED_COPY_REQUIRED",
        "reason": "Data-only reconstruction cannot preserve every workbook feature. In-place replacement is blocked pending preservation verification; use a separate versioned XLSX copy." ,
        "has_macros": False,
        "has_activex": False,
        "has_pivots": False,
        "managed_sheets": managed_found,
        "user_columns": user_columns,
        "unrelated_sheets": unrelated_sheets,
    }


def _read_existing_workbook_state(target_path: Path | io.BytesIO) -> tuple[dict[str, dict[str, Any]], dict[str, list[list[Any]]]]:
    sheets = _read_ooxml_sheets(target_path)
    managed_data: dict[str, dict[str, Any]] = {}
    unrelated_data: dict[str, list[list[Any]]] = {}
    for sname, all_rows in sheets.items():
        if sname in MANAGED_SHEETS:
            if not all_rows:
                continue
            headers = [str(h).strip() if h is not None else "" for h in all_rows[0]]
            _, key_col, _, _ = MANAGED_SHEETS[sname]
            if key_col not in headers:
                raise ValueError(f"Managed sheet {sname} has no canonical identity column; preserve the original workbook and correct its structure.")
            named=[h.casefold() for h in headers if h]
            if len(named)!=len(set(named)):
                raise ValueError(f"Duplicate managed headers in {sname}; no safe key-preserving update.")
            key_idx = headers.index(key_col)
            rows_by_key: dict[str, dict[str, Any]] = {}
            for raw_row in all_rows[1:]:
                key_val = raw_row[key_idx] if key_idx < len(raw_row) else ""
                if key_val in (None, ""):
                    if any(v not in (None,"") for v in raw_row):
                        raise ValueError(f"Unkeyed user content in {sname}; assign a canonical identity or move it outside the managed sheet before updating.")
                    continue
                if any(v not in (None,"") and (i>=len(headers) or not headers[i]) for i,v in enumerate(raw_row)):
                    raise ValueError(f"Unnamed user columns in {sname}; name them before updating.")
                row_dict = {headers[i]: (raw_row[i] if i < len(raw_row) else "") for i in range(len(headers)) if headers[i]}
                if str(key_val) in rows_by_key:
                    raise ValueError(f"Duplicate canonical key in {sname}; no safe key-preserving update.")
                rows_by_key[str(key_val)] = row_dict
            managed_data[sname] = {"headers": headers, "rows_by_key": rows_by_key}
        elif sname != "DOCUMENT EXPLORER":
            unrelated_data[sname] = all_rows
    return managed_data, unrelated_data


def _write_static_sheet(book: xlsxwriter.Workbook, name: str, grid: list[list[Any]], header_fmt: Any) -> None:
    ws = book.add_worksheet(name[:31])
    for r_idx, row in enumerate(grid):
        for c_idx, val in enumerate(row):
            if val is None or val == "":
                continue
            fmt = header_fmt if r_idx == 0 else None
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                ws.write_number(r_idx, c_idx, val, fmt)
            else:
                ws.write_string(r_idx, c_idx, str(val), fmt)


def _preview_token(target_sha, datasets, mode, policy, explorer):
    material={"target":target_sha,"datasets":datasets,"mode":mode,"policy":policy,"explorer":bool(explorer)}
    return hashlib.sha256(json.dumps(material,sort_keys=True,ensure_ascii=False,default=str).encode("utf-8")).hexdigest()


def preview_workbook_update(target_path, datasets, *, target_fn, reconcile_policy="keep_approved", include_explorer=False):
    """Read-only comparison pinned to exact workbook bytes and approved dataset."""
    target=Path(target_path).resolve()
    info=inspect_target_workbook(target)
    if info["status"]=="UNSUPPORTED":return info
    raw=target.read_bytes()
    target_sha=hashlib.sha256(raw).hexdigest()
    existing,_=_read_existing_workbook_state(io.BytesIO(raw))
    counts={}
    differences=[]
    total=0
    for name,(_,key,rows_key,fields_key) in MANAGED_SHEETS.items():
        old=existing.get(name,{}).get("rows_by_key",{})
        new={str(row[key]):row for row in datasets[rows_key]}
        if len(new)!=len(datasets[rows_key]):raise ValueError("Duplicate approved canonical identity.")
        changed=0
        for identity in old.keys() & new.keys():
            for field in datasets[fields_key]:
                if field==key or field not in old[identity]:continue
                a,b=old[identity][field],new[identity].get(field,"")
                if str(a if a is not None else "")!=str(b if b is not None else ""):
                    changed+=1
                    if len(differences)<200:differences.append({"sheet":name,"key":identity,"field":field,"existing_value":a,"approved_value":b})
        total+=changed
        counts[name]={"existing":len(old),"added":len(new.keys()-old.keys()),"removed":len(old.keys()-new.keys()),"changed_cells":changed}
    compatible=False
    reason=info["reason"]
    patch=None
    if include_explorer:
        reason="Adding or rebuilding the Document Explorer requires a separate versioned copy."
    if target.suffix.lower()==".xlsx" and not any(info.get(k) for k in ("has_macros","has_activex","has_pivots")) and reconcile_policy=="keep_approved" and not include_explorer:
        try:
            generated=excel_multisheet.build_multisheet_workbook(datasets,target_fn=target_fn)
            _,patch=workbook_patch.prepare_patch(raw,generated,MANAGED_SHEETS)
            compatible=True
            reason="Compatible managed native tables; original workbook package parts retained. Existing row order and user cells are preserved."
        except (workbook_patch.UnsupportedUpdate,ValueError,KeyError,IndexError,ET.ParseError,zipfile.BadZipFile) as exc:
            reason=str(exc)
    if compatible:
        counts=patch["sheets"];differences=patch["changes"];total=patch["changed_cells"]
    if _sha256_file(target)!=target_sha:
        raise ValueError("Workbook changed during preview; inspect it again.")
    return {**info,"status":"COMPATIBLE_IN_PLACE" if compatible else "VERSIONED_COPY_REQUIRED",
            "reason":reason,"sha256":target_sha,"counts":counts,"differences":differences,
            "changed_cells":total,"differences_truncated":total>len(differences),
            "tokens":{mode:_preview_token(target_sha,datasets,mode,reconcile_policy,include_explorer)
                      for mode in (("update","versioned_copy") if compatible else ("versioned_copy",))}}


def _publish_preserving_patch(target,datasets,target_fn,backup_dir,expected_preview):
    if target.suffix.lower()!=".xlsx":
        raise ValueError("In-place replacement is disabled for unverified XLSM workbooks.")
    raw=target.read_bytes()
    original_sha=hashlib.sha256(raw).hexdigest()
    if not expected_preview or expected_preview!=_preview_token(original_sha,datasets,"update","keep_approved",False):
        raise ValueError("Inspect and confirm the current workbook and approved data before in-place update.")
    generated=excel_multisheet.build_multisheet_workbook(datasets,target_fn=target_fn)
    payload,report=workbook_patch.prepare_patch(raw,generated,MANAGED_SHEETS)
    # Re-open and re-evaluate the exact proposed archive. A second patch must
    # find no changes or additional rows; otherwise publication is forbidden.
    _,verified=workbook_patch.prepare_patch(payload,generated,MANAGED_SHEETS)
    if verified["changed_cells"] or any(x["added"] for x in verified["sheets"].values()):
        raise OSError("Managed table value/link reconciliation failed.")
    bdir=Path(backup_dir).resolve();bdir.mkdir(parents=True,exist_ok=True)
    tag=datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")+"_"+uuid.uuid4().hex
    backup=bdir/f"{target.stem}_backup_{tag}{target.suffix}"
    with backup.open("xb") as h:
        h.write(raw);h.flush();os.fsync(h.fileno())
    if _sha256_file(backup)!=original_sha:raise OSError("Backup verification failed.")
    temp=target.with_name("."+target.name+"."+uuid.uuid4().hex+".tmp")
    try:
        with temp.open("xb") as h:
            h.write(payload);h.flush();os.fsync(h.fileno())
        if _sha256_file(temp)!=hashlib.sha256(payload).hexdigest():raise OSError("Staged output verification failed.")
        if _sha256_file(target)!=original_sha:raise ValueError("Existing workbook changed after preview; inspect again.")
        # Excel's normal Windows sharing lock rejects replacement of an open workbook.
        os.replace(temp,target)
    finally:
        temp.unlink(missing_ok=True)
    return {"mode":"update","output_path":str(target),"backup_path":str(backup),
            "backup_sha256":original_sha,"output_sha256":_sha256_file(target),
            "preserved_columns":{name:r["preserved_user_columns"] for name,r in report["sheets"].items()},
            "unrelated_sheets_preserved":inspect_target_workbook(target).get("unrelated_sheets",[]),
            "archived_orphans_count":0,"managed_conflicts_count":report["changed_cells"],
            "managed_conflicts":report["changes"],"preservation":"original_package_managed_table_patch"}


def safe_update_workbook(
    target_path: str | Path,
    datasets: dict[str, Any],
    *,
    target_fn: Callable[[Any], str | None],
    backup_dir: str | Path,
    mode: str = "update",
    reconcile_policy: str = "keep_approved",
    include_explorer: bool = False,
    expected_preview: str | None = None,
) -> dict[str, Any]:
    """Safely update an existing compatible workbook or create a versioned copy while preserving user columns by stable key."""
    if mode not in ("update", "versioned_copy"):
        raise ValueError("mode must be 'update' or 'versioned_copy'")
    if reconcile_policy not in ("keep_approved", "preserve_user_edits"):
        raise ValueError("reconcile_policy must be 'keep_approved' or 'preserve_user_edits'")

    target = Path(target_path).resolve()
    info = inspect_target_workbook(target)
    if info["status"] == "UNSUPPORTED":
        raise ValueError(info["reason"])
    if mode == "update":
        if reconcile_policy!="keep_approved" or include_explorer:
            raise ValueError("Choose a separate copy for schema changes or prior-value columns.")
        return _publish_preserving_patch(target,datasets,target_fn,backup_dir,expected_preview)
    bdir = Path(backup_dir).resolve()
    bdir.mkdir(parents=True, exist_ok=True)
    orig_sha = _sha256_file(target)
    if expected_preview and expected_preview!=_preview_token(orig_sha,datasets,mode,reconcile_policy,include_explorer):
        raise ValueError("Workbook or approved data changed after preview; inspect again.")
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ") + "_" + uuid.uuid4().hex
    backup_path = bdir / f"{target.stem}_backup_{stamp}{target.suffix}"
    shutil.copy2(target, backup_path)
    if _sha256_file(backup_path) != orig_sha:
        backup_path.unlink(missing_ok=True)
        raise OSError("Backup verification failed; aborting workbook update.")

    # The copy is built from the exact verified backup, not from a second
    # mutable read of the user's live workbook.
    managed_existing, unrelated_sheets = _read_existing_workbook_state(backup_path)

    merged = {
        "index_rows": [dict(r) for r in datasets["index_rows"]],
        "revision_rows": [dict(r) for r in datasets["revision_rows"]],
        "transaction_rows": [dict(r) for r in datasets["transaction_rows"]],
        "index_fields": list(datasets["index_fields"]),
        "revision_fields": list(datasets["revision_fields"]),
        "transaction_fields": list(datasets["transaction_fields"]),
        "ambiguity_flags": list(datasets.get("ambiguity_flags", [])),
    }

    preserved_columns: dict[str, list[str]] = {}
    managed_conflicts: list[dict[str, Any]] = []
    archived_orphans: list[dict[str, Any]] = []

    for sname, (_, key_col, rows_key, fields_key) in MANAGED_SHEETS.items():
        if sname not in managed_existing:
            continue
        old_headers = managed_existing[sname]["headers"]
        old_by_key = managed_existing[sname]["rows_by_key"]
        managed_field_set = set(merged[fields_key])
        merged[fields_key]=[h for h in old_headers if h in managed_field_set]+[h for h in merged[fields_key] if h not in old_headers]
        extra_cols = [h for h in old_headers if h and h not in managed_field_set]
        if extra_cols:
            merged[fields_key].extend(extra_cols)
            preserved_columns[sname] = extra_cols

        seen_keys: set[str] = set()
        for row in merged[rows_key]:
            k = str(row.get(key_col, ""))
            seen_keys.add(k)
            old_row = old_by_key.get(k)
            if not old_row:
                continue
            for col in extra_cols:
                row[col] = old_row.get(col, "")
            for mcol in managed_field_set:
                if mcol in (key_col, "Revision Count", "Event Count", "Revision Event Count", "Event Date", "Latest Event Date", "Source Modified Date"):
                    continue
                if mcol not in old_row:
                    continue
                old_val = "" if old_row[mcol] is None else str(old_row[mcol]).strip()
                new_val = "" if row.get(mcol) is None else str(row.get(mcol)).strip()
                if old_val and old_val != new_val:
                    managed_conflicts.append({
                        "sheet": sname,
                        "key": k,
                        "field": mcol,
                        "existing_value": old_val,
                        "approved_value": new_val,
                        "resolution": reconcile_policy,
                    })
                    if reconcile_policy == "preserve_user_edits":
                        # Keep approved values authoritative. Preserve the prior value separately.
                        note_col = "Prior user value - " + mcol
                        while note_col in managed_field_set or note_col in extra_cols:
                            note_col += " (previous)"
                        if note_col not in merged[fields_key]:
                            merged[fields_key].append(note_col)
                            preserved_columns.setdefault(sname, []).append(note_col)
                        row[note_col] = old_row[mcol]

        if extra_cols:
            for old_key, old_row in old_by_key.items():
                if old_key in seen_keys:
                    continue
                notes = {c: old_row.get(c, "") for c in extra_cols if old_row.get(c) not in (None, "")}
                if notes:
                    archived_orphans.append({
                        "Source Sheet": sname,
                        "Canonical Key": old_key,
                        "Document No.": str(old_row.get("Document No.", "")),
                        "Archived User Columns": "; ".join(f"{c}={v}" for c, v in notes.items()),
                    })

    prior_archive=unrelated_sheets.pop("ARCHIVED_USER_NOTES",[])
    if prior_archive:
        hdr=[str(h) for h in prior_archive[0]]
        for row in prior_archive[1:]:
            if any(v not in (None,"") for v in row):
                archived_orphans.append({h:row[i] if i<len(row) else "" for i,h in enumerate(hdr)})
    preflight = excel_multisheet.capacity_preflight(merged, target_fn=target_fn)
    if not preflight["fits_single_workbook"]:
        raise ValueError("Updated workbook exceeds Excel limits after preserving user columns: " + "; ".join(preflight["reasons"]))

    out = io.BytesIO()
    with xlsxwriter.Workbook(out, {"in_memory": True, "strings_to_formulas": False, "strings_to_urls": False}) as book:
        date_fmt = book.add_format({"num_format": "dd/mm/yyyy"})
        header_fmt = book.add_format({"bold": True})
        for sname, (tname, _, rows_key, fields_key) in MANAGED_SHEETS.items():
            excel_multisheet._write_table_sheet(
                book,
                sname,
                tname,
                merged[rows_key],
                merged[fields_key],
                target_fn=target_fn,
                date_fmt=date_fmt,
                header_fmt=header_fmt,
            )
        if include_explorer:
            excel_multisheet._write_document_explorer_sheet(
                book, merged["index_rows"], merged["index_fields"], header_fmt=header_fmt
            )
        if archived_orphans:
            orphan_fields = list(dict.fromkeys(["Source Sheet", "Canonical Key", "Document No.", "Archived User Columns"]+[h for row in archived_orphans for h in row]))
            excel_multisheet._write_table_sheet(
                book,
                "ARCHIVED_USER_NOTES",
                "NMDC_ARCHIVED_USER_NOTES",
                archived_orphans,
                orphan_fields,
                target_fn=target_fn,
                date_fmt=date_fmt,
                header_fmt=header_fmt,
            )
        for uname, ugrid in unrelated_sheets.items():
            _write_static_sheet(book, uname, ugrid, header_fmt)

    wb_bytes = out.getvalue()
    with zipfile.ZipFile(io.BytesIO(wb_bytes), "r") as check_zf:
        if check_zf.testzip() is not None:
            raise OSError("Generated updated workbook failed OOXML ZIP verification.")

    if mode == "versioned_copy":
        dest = target.with_name(f"{target.stem}_updated_{stamp}.xlsx")
    else:
        dest = target

    tmp_path = dest.with_name(f".{dest.name}.{uuid.uuid4().hex}.tmp")
    try:
        with tmp_path.open("xb") as handle:
            handle.write(wb_bytes)
            handle.flush()
            os.fsync(handle.fileno())
        if _sha256_file(target) != orig_sha:
            raise ValueError("Existing workbook changed after backup; inspect it again.")
        # Atomic publication without replacing any pre-existing file. If the destination
        # filesystem cannot support a hard link, fail safely rather than overwrite.
        os.link(tmp_path, dest)
    finally:
        tmp_path.unlink(missing_ok=True)

    return {
        "mode": mode,
        "output_path": str(dest),
        "backup_path": str(backup_path),
        "backup_sha256": orig_sha,
        "output_sha256": _sha256_file(dest),
        "preserved_columns": preserved_columns,
        "unrelated_sheets_preserved": list(unrelated_sheets.keys()),
        "archived_orphans_count": len(archived_orphans),
        "managed_conflicts_count": len(managed_conflicts),
        "managed_conflicts": managed_conflicts[:200],
    }
