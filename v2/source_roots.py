"""Multi-source folder configuration, workflow mode, and dashboard portfolio analytics (T01 / R01-R06)."""
from __future__ import annotations

import hashlib
from collections import Counter, defaultdict
from pathlib import Path


def _overlap(a: Path, b: Path) -> bool:
    return a == b or a in b.parents or b in a.parents


def _root_id(path_str: str) -> str:
    return "src-" + hashlib.sha256(path_str.casefold().encode("utf-8")).hexdigest()[:12]


def normalize_roots(settings: dict, workspace_root: Path) -> list[dict]:
    """Return normalized multi-source root entries, preserving backward compatibility with data_dir."""
    raw = settings.get("source_roots")
    entries: list[dict] = []
    seen: set[str] = set()
    if isinstance(raw, list):
        for item in raw:
            if not isinstance(item, dict):
                continue
            p_str = str(item.get("path", "")).strip()
            if not p_str:
                continue
            key = p_str.casefold()
            if key in seen:
                continue
            seen.add(key)
            p = Path(p_str)
            exists = p.is_dir()
            entries.append({
                "id": str(item.get("id") or _root_id(p_str)),
                "path": p_str,
                "enabled": bool(item.get("enabled", True)),
                "status": "AVAILABLE" if exists else "UNAVAILABLE",
                "note": str(item.get("note", "")),
            })
    if not entries and settings.get("data_dir"):
        p_str = str(settings["data_dir"]).strip()
        if p_str:
            p = Path(p_str)
            entries.append({
                "id": _root_id(p_str),
                "path": p_str,
                "enabled": True,
                "status": "AVAILABLE" if p.is_dir() else "UNAVAILABLE",
                "note": "",
            })
    return entries


def _sync_primary_data_dir(settings: dict, roots: list[dict]) -> None:
    settings["source_roots"] = [
        {"id": r["id"], "path": r["path"], "enabled": bool(r["enabled"]), "note": r.get("note", "")}
        for r in roots
    ]
    enabled = [r["path"] for r in roots if r.get("enabled")]
    if enabled:
        settings["data_dir"] = enabled[0]
    else:
        settings.pop("data_dir", None)


def _push_undo(settings: dict, previous_roots: list[dict]) -> None:
    stack = list(settings.get("source_roots_undo", []))
    stack.append(previous_roots)
    settings["source_roots_undo"] = stack[-15:]


def validate_new_root(candidate: Path, workspace_root: Path, existing_roots: list[dict]) -> Path:
    resolved = candidate.resolve(strict=True)
    if not resolved.is_dir():
        raise ValueError("Selected source path is not a folder.")
    ws = workspace_root.resolve()
    if _overlap(resolved, ws):
        raise ValueError("Source folder and application workspace must be separate.")
    for item in existing_roots:
        existing_path = Path(item["path"])
        try:
            existing_resolved = existing_path.resolve()
        except OSError:
            existing_resolved = existing_path
        if _overlap(resolved, existing_resolved):
            raise ValueError(f"Source folder overlaps existing configured source: {item['path']}")
    return resolved


def add_source_root(settings: dict, workspace_root: Path, folder_path: str, note: str = "") -> list[dict]:
    roots = normalize_roots(settings, workspace_root)
    resolved = validate_new_root(Path(folder_path), workspace_root, roots)
    _push_undo(settings, [dict(r) for r in roots])
    roots.append({
        "id": _root_id(str(resolved)),
        "path": str(resolved),
        "enabled": True,
        "status": "AVAILABLE",
        "note": str(note or "").strip(),
    })
    _sync_primary_data_dir(settings, roots)
    settings["requires_rescan"] = True
    return normalize_roots(settings, workspace_root)


def update_source_roots(settings: dict, workspace_root: Path, action: str, ids: list[str] | None = None, enabled: bool | None = None) -> list[dict]:
    roots = normalize_roots(settings, workspace_root)
    if action == "undo":
        stack = list(settings.get("source_roots_undo", []))
        if not stack:
            raise ValueError("No source folder change available to undo.")
        restored = stack.pop()
        settings["source_roots_undo"] = stack
        _sync_primary_data_dir(settings, restored)
        settings["requires_rescan"] = True
        return normalize_roots(settings, workspace_root)

    if action == "set_included":
        # An empty list explicitly means exclude every configured folder.
        # A missing, malformed, stale or unknown selection is never treated as all.
        if not isinstance(ids,list) or any(not isinstance(i,str) for i in ids) or len(set(ids))!=len(ids):
            raise ValueError("Provide the exact included source-folder identities.")
        target_ids=set(ids)
        if not target_ids.issubset({r["id"] for r in roots}):
            raise ValueError("Source folder list changed; refresh the Dashboard.")
        if any(r["enabled"]!=(r["id"] in target_ids) for r in roots):
            _push_undo(settings,[dict(r) for r in roots])
            for row in roots:
                row["enabled"]=row["id"] in target_ids
            _sync_primary_data_dir(settings,roots)
            settings["requires_rescan"]=True
        return normalize_roots(settings,workspace_root)

    target_ids = set(ids or [])
    if action == "toggle":
        if enabled is None:
            raise ValueError("Specify enabled=true or enabled=false.")
        _push_undo(settings, [dict(r) for r in roots])
        changed = False
        for r in roots:
            if not target_ids or r["id"] in target_ids:
                r["enabled"] = bool(enabled)
                changed = True
        if not changed:
            raise ValueError("No matching source folder selected.")
        _sync_primary_data_dir(settings, roots)
        settings["requires_rescan"] = True
        return normalize_roots(settings, workspace_root)

    if action == "remove":
        if not target_ids:
            raise ValueError("Select one or more source folders to remove from configuration.")
        remaining = [r for r in roots if r["id"] not in target_ids]
        if len(remaining) == len(roots):
            raise ValueError("No matching source folder found to remove.")
        _push_undo(settings, [dict(r) for r in roots])
        # Removing from configuration NEVER touches disk files or approved index records.
        _sync_primary_data_dir(settings, remaining)
        settings["requires_rescan"] = True
        return normalize_roots(settings, workspace_root)

    raise ValueError(f"Unsupported source root action: {action}")


def build_project_portfolio(documents: list[dict], revisions: list[dict], events: list[dict]) -> dict:
    """Compute dynamic main-group (e.g., METHODS/TECH) counts per project from real records only."""
    main_groups = sorted({str(r.get("Source Family") or "UNCLASSIFIED") for r in documents})
    projects: dict[str, dict] = {}

    def ensure(proj_no: str, proj_name: str = "") -> dict:
        key = proj_no or "UNKNOWN"
        if key not in projects:
            projects[key] = {
                "project_no": key,
                "project_name": proj_name or key,
                "documents": 0,
                "revisions": 0,
                "events": 0,
                "groups": {g: 0 for g in main_groups},
                "unclassified": 0,
            }
        elif proj_name and projects[key]["project_name"] == key:
            projects[key]["project_name"] = proj_name
        return projects[key]

    for d in documents:
        p = ensure(str(d.get("Project No.") or ""), str(d.get("Project Name") or ""))
        p["documents"] += 1
        grp = str(d.get("Source Family") or "UNCLASSIFIED")
        p["groups"][grp] = p["groups"].get(grp, 0) + 1
        if str(d.get("Discipline") or "UNCLASSIFIED").upper() == "UNCLASSIFIED":
            p["unclassified"] += 1

    for r in revisions:
        p = ensure(str(r.get("Project No.") or ""))
        p["revisions"] += 1

    for e in events:
        p = ensure(str(e.get("Project No.") or ""))
        p["events"] += 1

    rows = sorted(projects.values(), key=lambda x: (-x["documents"], x["project_no"]))
    return {
        "project_count": len(rows),
        "main_groups": main_groups,
        "projects": rows,
    }


def workflow_progress(settings: dict, workspace_root: Path, approved_run: str, proposal: dict, job: dict) -> dict:
    """Compute measured 5-stage workflow state (Setup -> Files -> Classification -> Review -> Results).
    Never invents percentages or ETAs."""
    roots = normalize_roots(settings, workspace_root)
    enabled_available = [r for r in roots if r["enabled"] and r["status"] == "AVAILABLE"]
    mode = settings.get("workflow_mode", "update" if approved_run else "new")
    if mode not in ("new", "update"):
        mode = "update" if approved_run else "new"

    has_sources = len(enabled_available) > 0
    has_proposal = bool(proposal and proposal.get("run"))
    has_approved = bool(approved_run)
    usable_approved = has_approved and mode != "new"
    job_status = str(job.get("status", "idle"))
    flags = proposal.get("flags", []) if proposal else []
    blocking_flags = [f for f in flags if str(f.get("Flag Level", "")).upper() == "BLOCKING"]

    stages = [
        {
            "id": "Dashboard",
            "label": "Setup",
            "status": "completed" if has_sources else "active",
            "accessible": True,
            "reason": "",
        },
        {
            "id": "Files",
            "label": "Files",
            "status": "in_progress" if job_status == "running" else ("completed" if has_proposal else ("ready" if has_sources else "disabled")),
            "accessible": has_sources or has_proposal or usable_approved,
            "reason": "" if (has_sources or has_proposal or usable_approved) else "Select at least one available source folder first.",
        },
        {
            "id": "Classification",
            "label": "Classification",
            "status": "ready" if (has_proposal or usable_approved) else "disabled",
            "accessible": has_proposal or usable_approved,
            "reason": "" if (has_proposal or usable_approved) else "Discover and stage files before configuring classifications.",
        },
        {
            "id": "Review",
            "label": "Review",
            "status": "attention" if (has_proposal and blocking_flags) else ("ready" if has_proposal else ("completed" if usable_approved else "disabled")),
            "accessible": has_proposal or usable_approved,
            "reason": "" if (has_proposal or usable_approved) else "Run file extraction to generate a staged proposal for review.",
        },
        {
            "id": "Results",
            "label": "Results",
            "status": "ready" if (has_approved and mode != "new") else ("disabled" if not has_approved else "faded"),
            "accessible": has_approved,
            "reason": "" if has_approved else "Approve a reviewed index snapshot before generating Excel outputs.",
        },
    ]

    if not has_sources:
        next_action = {"label": "Add Source Folder", "stage": "Dashboard"}
    elif not has_proposal:
        next_action = {"label": "Discover Files", "stage": "Files"}
    elif blocking_flags:
        next_action = {"label": f"Resolve {len(blocking_flags)} Blocking Issue(s)", "stage": "Review"}
    else:
        next_action = {"label": "Review & Approve Proposal", "stage": "Review"}

    return {
        "workflow_mode": mode,
        "prior_index_faded": mode == "new" and has_approved,
        "stages": stages,
        "next_action": next_action,
        "extraction_issues": len(flags),
        "blocking_issues": len(blocking_flags),
    }
