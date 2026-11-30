"""AI Support Centre, privacy-redacted numbered support reports, and safe update verification (RC-NMDC-UX-001 R26-R28)."""
from __future__ import annotations

import hashlib
import json
import os
import platform
import re
import shutil
import sqlite3
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import xlsxwriter

from nmdc_profiler import parser_profiles

LIFECYCLE_STATES = ("reported", "investigation", "tested_fix", "installed", "retry", "verified_closed")
ALLOWED_CATEGORIES = (
    "extraction_issue",
    "classification_issue",
    "excel_export_issue",
    "performance_issue",
    "ui_issue",
    "recovery_issue",
    "general_support",
)
MAX_UPDATE_BYTES = 512 * 1024 * 1024
MAX_UPDATE_FILES = 10_000

_SECRET_RE = re.compile(
    r"(?i)(bearer\s+[A-Za-z0-9._~+/=-]+|authorization\s*:\s*[^\r\n]+|(?:api[_-]?key|secret|token|password)[\"']?\s*[:=]\s*[\"']?[^\s\"',;]+)"
)


def _utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def redact_sensitive_text(text: str) -> str:
    if not text:
        return ""
    return _SECRET_RE.sub("[REDACTED]", str(text))


def collect_health_diagnostics(app: Any) -> dict[str, Any]:
    """Collect read-only environment, dependency, source, and workspace health diagnostics."""
    roots = app.list_source_roots() if hasattr(app, "list_source_roots") else []
    accessible_roots = sum(1 for r in roots if r.get("enabled") and r.get("status") == "AVAILABLE")
    unavailable_roots = sum(1 for r in roots if r.get("enabled") and r.get("status") != "AVAILABLE")
    approved = app.approved()
    approved_ok = True
    approved_note = f"{len(approved.get('records', []))} approved events"
    if approved.get("run_id"):
        rec_path = app.state / "approved" / "versions" / approved["run_id"] / "records.jsonl"
        if not rec_path.is_file():
            approved_ok = False
            approved_note = "Approved records file missing"

    report_ok = True
    report_dir = ""
    try:
        report_dir = str(app.report_directory())
    except Exception as exc:
        report_ok = False
        report_dir = f"ERROR: {exc}"

    free_mb = round(shutil.disk_usage(app.root).free / (1024 * 1024), 1)
    profiles = parser_profiles.load_profiles(app.config)

    checks = [
        {"id": "python", "label": "Python Runtime", "status": "ok", "detail": sys.version.split()[0]},
        {"id": "xlsxwriter", "label": "Excel Writer (xlsxwriter)", "status": "ok", "detail": getattr(xlsxwriter, "__version__", "installed")},
        {"id": "sqlite", "label": "Read Model (SQLite)", "status": "ok", "detail": sqlite3.sqlite_version},
        {
            "id": "sources",
            "label": "Source Folder Permissions",
            "status": "ok" if unavailable_roots == 0 else "warn",
            "detail": f"{accessible_roots} accessible, {unavailable_roots} unavailable",
        },
        {
            "id": "approved",
            "label": "Approved Snapshot Integrity",
            "status": "ok" if approved_ok else "error",
            "detail": approved_note,
        },
        {
            "id": "parser_profiles",
            "label": "Parser Profile Registry",
            "status": "ok",
            "detail": f"{len(profiles)} structure-based profile(s) loaded",
        },
        {
            "id": "reports",
            "label": "Report Output Boundary",
            "status": "ok" if report_ok else "error",
            "detail": report_dir,
        },
        {
            "id": "storage",
            "label": "Workspace Free Storage",
            "status": "ok" if free_mb >= 100 else "warn",
            "detail": f"{free_mb} MB free",
        },
    ]
    overall = "error" if any(c["status"] == "error" for c in checks) else "warn" if any(c["status"] == "warn" for c in checks) else "ok"
    return {
        "checked_at": _utc_now(),
        "platform": platform.platform(),
        "overall": overall,
        "checks": checks,
    }


def _register_path(app: Any) -> Path:
    d = app.state / "support"
    d.mkdir(parents=True, exist_ok=True)
    return d / "support_register.json"


def load_support_register(app: Any) -> list[dict[str, Any]]:
    p = _register_path(app)
    if not p.is_file():
        return []
    data = json.loads(p.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("Support register is invalid; recover it before generating reports.")
    return data


def _save_support_register(app: Any, entries: list[dict[str, Any]]) -> None:
    p = _register_path(app)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(entries, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, p)


def _next_support_sequence(support_root: Path, register: list[dict] | None = None) -> str:
    support_root.mkdir(parents=True, exist_ok=True)
    nums = [int(p.name) for p in support_root.iterdir() if p.is_dir() and p.name.isdigit()]
    nums.extend(int(str(e.get("sequence"))) for e in (register or []) if str(e.get("sequence","")).isdigit())
    return f"{(max(nums, default=0) + 1):04d}"


def create_support_report(app: Any, body: dict[str, Any]) -> dict[str, Any]:
    """Generate a privacy-redacted numbered SUPPORT_REPORTS/0001 package outside DATA and project root."""
    category = str(body.get("category") or "general_support").strip()
    if category not in ALLOWED_CATEGORIES:
        raise ValueError(f"Invalid support category: {category}")
    title = redact_sensitive_text(str(body.get("title") or "").strip())
    summary = redact_sensitive_text(str(body.get("summary") or "").strip())
    if not title or not summary:
        raise ValueError("Support report requires both a title and summary.")
    active_screen = redact_sensitive_text(str(body.get("screen") or "Unknown").strip())
    root_issue_id = str(body.get("root_issue_id") or "").strip()
    expected = redact_sensitive_text(str(body.get("expected") or "").strip())
    actual = redact_sensitive_text(str(body.get("actual") or summary).strip())
    register = load_support_register(app)

    report_parent = app.report_directory()
    support_root = report_parent / "SUPPORT_REPORTS"
    seq = _next_support_sequence(support_root, register)
    folder = support_root / seq
    folder.mkdir(parents=True, exist_ok=False)

    diagnostics = collect_health_diagnostics(app)
    for check in diagnostics["checks"]:
        check["detail"] = redact_sensitive_text(str(check.get("detail", "")))

    # Cross-reference root issue without creating duplicate linkage.
    linked_root = ""
    if root_issue_id:
        existing_ids = {e.get("report_id") for e in register}
        if root_issue_id in existing_ids:
            linked_root = root_issue_id

    report_id = f"SUP-{seq}"
    payload = {
        "report_id": report_id,
        "sequence": seq,
        "created_at": _utc_now(),
        "category": category,
        "title": title,
        "summary": summary,
        "expected": expected,
        "actual": actual,
        "approved_run": app.approved().get("run_id", ""),
        "screen": active_screen,
        "root_issue_id": linked_root,
        "status": "reported",
        "retry_verified": False,
        "diagnostics": diagnostics,
        "privacy": {
            "raw_source_rows_included": False,
            "known_secret_patterns_redacted": True,
            "manual_privacy_review_required_before_sharing": True,
        },
    }

    md_lines = [
        f"# NMDC Support Report {report_id}",
        "",
        f"- **Created:** {payload['created_at']}",
        f"- **Category:** {category}",
        f"- **Screen:** {active_screen}",
        f"- **Status:** reported",
        f"- **Root Issue Ref:** {linked_root or 'None'}",
        "",
        "## Issue Summary",
        f"**{title}**",
        "",
        summary,
        "",
        "## Expected and actual",
        f"Expected: {expected or 'Not supplied'}",
        f"Actual: {actual}",
        "",
        "## Privacy review",
        "- No source workbooks or raw document rows are automatically collected. Known secret patterns are redacted; review all text and paths before sharing.",
        "",
        "## Environment Diagnostics",
    ]
    for chk in diagnostics["checks"]:
        md_lines.append(f"- **{chk['label']}:** `{chk['status']}` — {chk['detail']}")

    (folder / "SUPPORT_REPORT.md").write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    (folder / "diagnostics.json").write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    (folder / "AI_REPAIR_REQUEST.md").write_text(
        f"# NMDC controlled repair request {report_id}\n\n"
        "Read AGENTS.md, RC-NMDC-UX-001 and the current implementation PR. "
        "Review SUPPORT_REPORT.md and diagnostics.json only after the owner has reviewed privacy. "
        "Reproduce the exact issue using a sanitized synthetic fixture. Prefer configuration, then "
        "parser profile, then isolated adapter, then shared core only if necessary. Preserve DATA "
        "and approved snapshots. Use a separate branch, add permanent negative regression tests, "
        "provide exact source/build identity, actual test evidence, a trusted update and rollback plan. "
        "Do not merge or release without explicit owner approval. Do not mark the report verified "
        "until the original operation is actually retested.\n", encoding="utf-8")

    entry = {
        "report_id": report_id,
        "sequence": seq,
        "created_at": payload["created_at"],
        "category": category,
        "title": title,
        "screen": active_screen,
        "root_issue_id": linked_root,
        "status": "reported",
        "retry_verified": False,
        "folder": str(folder),
    }
    register.append(entry)
    _save_support_register(app, register)
    return entry


def update_support_status(app: Any, body: dict[str, Any]) -> dict[str, Any]:
    """Advance a support report lifecycle state; refuse verified_closed without retry verification."""
    report_id = str(body.get("report_id") or "").strip()
    new_status = str(body.get("status") or "").strip()
    if body.get("retry_verified") or new_status == "verified_closed":
        raise ValueError("Verified closure requires recorded engine retry evidence; caller-supplied confirmation is not accepted.")
    if new_status not in LIFECYCLE_STATES:
        raise ValueError(f"Invalid lifecycle state: {new_status}")
    register = load_support_register(app)
    for entry in register:
        if entry.get("report_id") == report_id:
            entry["status"] = new_status
            entry["updated_at"] = _utc_now()
            _save_support_register(app, register)
            return entry
    raise ValueError(f"Support report not found: {report_id}")


def verify_update_package(zip_path: str | Path, *, expected_schema: str = "nmdc-update-package-v1") -> dict[str, Any]:
    """Verify an update ZIP package strictly without extracting or executing any code."""
    p = Path(zip_path).resolve()
    if not p.is_file():
        raise ValueError("Update package file does not exist.")
    if p.suffix.lower() != ".zip":
        raise ValueError("Update package must be a .zip archive.")
    if p.stat().st_size > MAX_UPDATE_BYTES:
        raise ValueError("Update package exceeds maximum allowed size.")

    try:
        with zipfile.ZipFile(p, "r") as zf:
            infos = zf.infolist()
            if len(infos) > MAX_UPDATE_FILES:
                raise ValueError("Update package exceeds maximum allowed file count.")
            if sum(i.file_size for i in infos) > MAX_UPDATE_BYTES:
                raise ValueError("Update package uncompressed size exceeds maximum limit.")
            names = [i.filename for i in infos]
            if len(names) != len({n.casefold() for n in names}):
                raise ValueError("Update package contains duplicate or case-colliding entries.")
            if "package-manifest.json" not in names:
                raise ValueError("Update package is missing package-manifest.json.")

            for info in infos:
                mode = (info.external_attr >> 16) & 0xF000
                if mode == 0xA000:
                    raise ValueError(f"Update package contains forbidden symlink entry: {info.filename}")
                if info.filename.startswith("/") or "\\" in info.filename or ":" in info.filename:
                    raise ValueError(f"Update package contains unsafe path: {info.filename}")
                if any(part in (".", "..", "") or part.endswith((".", " ")) for part in info.filename.rstrip("/").split("/")):
                    raise ValueError(f"Update package contains path traversal: {info.filename}")

            # All count, expansion and path checks precede any decompression.
            if zf.getinfo("package-manifest.json").file_size > 4 * 1024 * 1024:
                raise ValueError("Update package manifest exceeds maximum size.")
            manifest = json.loads(zf.read("package-manifest.json").decode("utf-8"))
            if not isinstance(manifest, dict):
                raise ValueError("Invalid package manifest format.")
            if manifest.get("schema") != expected_schema:
                raise ValueError(f"Incompatible update package schema: {manifest.get('schema')}")
            if manifest.get("test_only") is True or str(manifest.get("channel", "")).upper() == "TEST_ONLY":
                raise ValueError("TEST_ONLY update packages are rejected for production installation.")
            files_spec = manifest.get("files")
            if not isinstance(files_spec, dict) or not files_spec:
                raise ValueError("Update package manifest has no verified file entries.")

            expected_names = set(files_spec.keys()) | {"package-manifest.json"}
            actual_names = {n for n in names if not n.endswith("/")}
            if actual_names != expected_names:
                raise ValueError("Update package contents do not match manifest file list.")

            for rel_name, meta in files_spec.items():
                if not isinstance(meta, dict) or not isinstance(meta.get("sha256"), str):
                    raise ValueError(f"Invalid manifest metadata for {rel_name}")
                raw = zf.read(rel_name)
                if type(meta.get("bytes")) is not int or len(raw) != meta["bytes"]:
                    raise ValueError(f"Byte length mismatch for {rel_name}")
                if hashlib.sha256(raw).hexdigest().lower() != meta["sha256"].lower():
                    raise ValueError(f"SHA-256 verification failed for {rel_name}")

            return {
                "verified": True,  # integrity only, for compatibility
                "publisher_verified": False,
                "compatibility_verified": False,
                "installable": False,
                "path": str(p),
                "schema": manifest["schema"],
                "version": str(manifest.get("version", "")),
                "channel": str(manifest.get("channel", "stable")),
                "files_verified": len(files_spec),
                "package_sha256": hashlib.sha256(p.read_bytes()).hexdigest(),
            }
    except (zipfile.BadZipFile, json.JSONDecodeError, UnicodeDecodeError, KeyError) as exc:
        raise ValueError(f"Invalid update package: {exc}") from exc
