"""AI Support Centre, privacy-redacted numbered support reports, and safe update verification (RC-NMDC-UX-001 R26-R28)."""
from __future__ import annotations

import hashlib
import base64
import binascii
import struct
import hmac
import io
import tempfile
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


def _selected_evidence(body):
    """Only explicit reviewed text and screenshot data; never open caller paths."""
    evidence=body.get("evidence") or {}
    if not isinstance(evidence,dict) or set(evidence)-{"sample_text","screenshot_png","reviewed","issue_url","pull_url"}:
        raise ValueError("Invalid selected support evidence.")
    attachments={}
    sample=evidence.get("sample_text","")
    if not isinstance(sample,str) or len(sample.encode("utf-8"))>48_000:
        raise ValueError("Sanitized sample/log exceeds 48 KB.")
    if sample.strip():
        attachments["SANITIZED_SAMPLE.txt"]=redact_sensitive_text(sample).encode("utf-8")
    image=evidence.get("screenshot_png","")
    if not isinstance(image,str) or len(image)>1_000_000:
        raise ValueError("Screenshot exceeds the safe size limit.")
    if image:
        try:
            raw=base64.b64decode(image,validate=True)
        except (ValueError,binascii.Error) as exc:
            raise ValueError("Invalid screenshot encoding.") from exc
        if len(raw)<33 or len(raw)>750_000 or not raw.startswith(b"\x89PNG\r\n\x1a\n") or raw[12:16]!=b"IHDR":
            raise ValueError("Choose a PNG screenshot under 750 KB.")
        width,height=struct.unpack(">II",raw[16:24])
        if not (0<width<=4096 and 0<height<=4096 and width*height<=8_000_000):
            raise ValueError("Screenshot exceeds allowed dimensions.")
        # Strip ancillary metadata (text, timestamps, EXIF, profiles, etc.)
        # and reject malformed/trailing bytes. Preview consent binds the exact
        # sanitized file, rather than copying hidden screenshot metadata.
        chunks=[raw[:8]];offset=8;seen=[];ended=False
        while offset<len(raw):
            if len(raw)-offset<12:raise ValueError("Truncated PNG screenshot.")
            length=struct.unpack(">I",raw[offset:offset+4])[0]
            end=offset+12+length
            if end>len(raw):raise ValueError("Truncated PNG screenshot chunk.")
            kind=raw[offset+4:offset+8];chunk=raw[offset+4:end-4]
            if binascii.crc32(chunk)&0xffffffff!=struct.unpack(">I",raw[end-4:end])[0]:
                raise ValueError("Corrupt PNG screenshot chunk.")
            if kind in (b"IHDR",b"PLTE",b"tRNS",b"IDAT",b"IEND"):
                chunks.append(raw[offset:end]);seen.append(kind)
            elif not (kind[0]&32):
                raise ValueError("Unsupported critical PNG screenshot chunk.")
            if kind==b"IEND":
                if length or end!=len(raw):raise ValueError("Unexpected PNG screenshot trailing data.")
                ended=True;break
            offset=end
        if not ended or seen.count(b"IHDR")!=1 or b"IDAT" not in seen or seen[0]!=b"IHDR":
            raise ValueError("Invalid PNG screenshot structure.")
        attachments["REVIEWED_SCREENSHOT.png"]=b"".join(chunks)
    links={}
    for key,kind in (("issue_url","issues"),("pull_url","pull")):
        value=evidence.get(key,"")
        if not isinstance(value,str):
            raise ValueError("Invalid GitHub reference.")
        value=value.strip()
        if value:
            if not re.fullmatch(r"https://github[.]com/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+/"+kind+r"/[1-9][0-9]*",value):
                raise ValueError("Use a GitHub issue or pull request URL without credentials or query parameters.")
            links[key]=value
    if attachments and evidence.get("reviewed") is not True:
        raise ValueError("Confirm that selected evidence has been reviewed and confidential content removed.")
    manifest=[{"name":name,"bytes":len(raw),"sha256":hashlib.sha256(raw).hexdigest()} for name,raw in sorted(attachments.items())]
    return attachments,manifest,links


def preview_support_report(app, body):
    """Preview exactly the local report context that will be written, without source rows."""
    text_fields = ("category", "title", "summary", "screen", "expected", "actual", "root_issue_id")
    payload = {key: redact_sensitive_text(str(body.get(key, "") or "").strip()) for key in text_fields}
    payload["category"] = payload["category"] or "general_support"
    if payload["category"] not in ALLOWED_CATEGORIES or not payload["title"] or not payload["summary"]:
        raise ValueError("Choose a support category and provide a title and summary.")
    from v2 import unchanged
    payload["build_identity"] = unchanged.build_identity()
    payload["approved_run"] = app.approved().get("run_id", "")
    include = body.get("include_diagnostics", True)
    if type(include) is not bool:raise ValueError("Invalid diagnostics selection.")
    diagnostics = collect_health_diagnostics(app) if include else {"checks":[]}
    diagnostics.pop("checked_at", None)
    for check in diagnostics["checks"]:
        check["detail"] = redact_sensitive_text(str(check.get("detail", "")))
    payload["retry_target"]=_retry_target(app,body)
    payload["diagnostics"] = diagnostics
    # Omit volatile free-space measurements from the consent preview.
    payload["diagnostics"]["checks"] = [c for c in diagnostics["checks"] if c.get("id") != "storage"]
    attachments,manifest,links=_selected_evidence(body)
    payload["attachments"]=manifest
    payload["links"]=links
    payload["sample_preview"]=attachments.get("SANITIZED_SAMPLE.txt",b"").decode("utf-8")
    payload["privacy"] = "No source workbook or document row is attached automatically. Explicit selected evidence is local only; inspect all text, paths and screenshot pixels before sharing."
    raw = json.dumps(payload, sort_keys=True, ensure_ascii=False).encode()
    return {"preview":payload,"token":hmac.new(app.token.encode(),raw,hashlib.sha256).hexdigest()}


def _retry_target(app, body):
    flag_id=body.get("flag_id")
    if not flag_id:return None
    proposal=app.proposal()
    flag=next((x for x in proposal.get("flags",[]) if x.get("Flag ID")==flag_id),None)
    if not flag or body.get("run")!=proposal.get("run"):raise ValueError("Select an existing flag from the current proposal.")
    source=flag.get("Source File","");sheet=flag.get("Worksheet Name","")
    if not source or not sheet:raise ValueError("Retry tracking requires a source and worksheet.")
    from nmdc_profiler.excel_bridge import load_latest_stage
    stage=load_latest_stage(app.state)
    files=stage["manifest"].get("files",[])
    digest=next((x.get("sha256") for x in files if x.get("relative_path")==source),None)
    if not digest:raise ValueError("Source identity unavailable for the selected flag.")
    return {"run":proposal["run"],"source":source,"worksheet":sheet,"code":flag["Flag Code"],"source_sha256":digest}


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
    target=_retry_target(app,body)
    preview=preview_support_report(app,body)
    attachments,attachment_manifest,links=_selected_evidence(body)
    if attachments and not body.get("preview_token"):
        raise ValueError("Inspect the exact evidence preview before generating the report.")
    if body.get("preview_token") is not None and not hmac.compare_digest(str(body["preview_token"]),preview["token"]):
        raise ValueError("Report context changed; inspect the privacy preview again.")

    report_parent = app.report_directory()
    support_root = report_parent / "SUPPORT_REPORTS"
    seq = _next_support_sequence(support_root, register)
    folder = support_root / seq
    folder.mkdir(parents=True, exist_ok=False)

    diagnostics = preview["preview"]["diagnostics"]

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
        "build_identity":preview["preview"]["build_identity"],
        "retry_target":target,
        "screen": active_screen,
        "root_issue_id": linked_root,
        "status": "reported",
        "retry_verified": False,
        "diagnostics": diagnostics,
        "attachments":attachment_manifest,
        "links":links,
        "privacy": {
            "raw_source_rows_automatically_included": False,
            "explicit_reviewed_evidence_included": bool(attachments),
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

    if links or attachment_manifest:
        md_lines.extend(["","## Explicit evidence and references"])
        for kind,url in links.items():md_lines.append(f"- {kind}: {url}")
        for attachment in attachment_manifest:
            md_lines.append("- {} ({} bytes; SHA-256 {})".format(attachment["name"],attachment["bytes"],attachment["sha256"]))
    for name,raw in attachments.items():
        (folder/name).write_bytes(raw)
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
        "attachments":attachment_manifest,
        "links":links,
        "retry_target":target,
    }
    register.append(entry)
    _save_support_register(app, register)
    return entry


def update_support_status(app: Any, body: dict[str, Any]) -> dict[str, Any]:
    """Advance a support report lifecycle state; refuse verified_closed without retry verification."""
    report_id = str(body.get("report_id") or "").strip()
    new_status = str(body.get("status") or "").strip()
    if body.get("retry_verified") or new_status in ("installed","verified_closed"):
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
                "kind":str(manifest.get("kind","")),
                "target_parser_version":str(manifest.get("target_parser_version","")),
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

def apply_profile_update(app, body):
    """Install only data-only profile configuration bound to an independently obtained digest.
    Executable updates remain a separately controlled release operation.
    """
    app.idle();app.require_clean_review()
    if body.get("confirm") is not True:raise ValueError("Confirm the reviewed configuration update.")
    expected=str(body.get("expected_sha256","")).lower().strip()
    if not re.fullmatch(r"[a-f0-9]{64}",expected):raise ValueError("Enter the package SHA-256 from an independently trusted release record.")
    path=Path(body.get("path","")).resolve()
    if not path.is_file() or path.suffix.lower()!=".zip" or path.stat().st_size>8*1024*1024:
        raise ValueError("Select a data-only parser update ZIP (maximum 8 MiB).")
    raw=path.read_bytes()
    if hashlib.sha256(raw).hexdigest()!=expected:raise ValueError("Package does not match the independently supplied digest.")
    entries=load_support_register(app)
    entry=next((e for e in entries if e.get("report_id")==body.get("report_id")),None)
    if not entry or not entry.get("retry_target") or entry.get("status")=="verified_closed":
        raise ValueError("Select an open extraction report with a tracked source/worksheet flag.")
    from nmdc_profiler.update_engine import DEFAULT_PARSER_VERSION,_write_json_atomic
    with tempfile.TemporaryDirectory() as d:
        local=Path(d)/"update.zip";local.write_bytes(raw)
        info=verify_update_package(local)
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            if set(z.namelist())!={"package-manifest.json","parser_profiles.json"}:
                raise ValueError("Only parser profile configuration packages can be installed here.")
            manifest=json.loads(z.read("package-manifest.json"))
            if info["kind"]!="parser-profile-config" or info["target_parser_version"]!=DEFAULT_PARSER_VERSION:
                raise ValueError("Package is not compatible with this parser version.")
            if manifest.get("report_id")!=entry["report_id"] or not str(manifest.get("test_evidence","")).strip():
                raise ValueError("Package must reference the selected report and its test evidence.")
            payload=z.read("parser_profiles.json")
            if len(payload)>2*1024*1024:raise ValueError("Profile configuration exceeds size limit.")
        candidate=json.loads(payload)
        if not isinstance(candidate,dict) or set(candidate)!={"profiles"} or not isinstance(candidate["profiles"],list):
            raise ValueError("Invalid profile configuration schema.")
        ids=[p.get("profile_id") for p in candidate["profiles"] if isinstance(p,dict)]
        if len(ids)!=len(candidate["profiles"]) or not ids or any(not isinstance(i,str) or not i for i in ids) or len(set(ids))!=len(ids):
            raise ValueError("Profile identifiers must be unique and nonempty.")
        (Path(d)/"parser_profiles.json").write_bytes(payload)
        loaded={p.profile_id:p for p in parser_profiles.load_profiles(d)}
        if not set(ids)<=set(loaded):raise ValueError("A supplied profile was rejected.")
    # Pin the most recent staged run at installation. A matching configuration
    # hash alone cannot show that a scan took place after this installation.
    from nmdc_profiler.excel_bridge import load_latest_stage
    pre_install_run=load_latest_stage(app.state).get("run_id","")
    backup=app.backup("Before data-only parser profile update")
    app.settings["requires_rescan"]=True;app.save_settings()
    target=app.config/"parser_profiles.json"
    if target.is_file():
        history=app.root/"config-history";history.mkdir(exist_ok=True)
        previous=target.read_bytes()
        archive=history/("parser_profiles-"+hashlib.sha256(previous).hexdigest()+".json")
        if not archive.exists():archive.write_bytes(previous)
    _write_json_atomic(target,candidate)
    entry["status"]="installed";entry["retry_verified"]=False
    entry["installation"]={"package_sha256":expected,"config_sha256":hashlib.sha256(target.read_bytes()).hexdigest(),"backup":backup,"test_evidence":str(manifest["test_evidence"]),"installed_at":_utc_now(),"pre_install_run":pre_install_run}
    _save_support_register(app,entries);app.invalidate()
    return entry


def verify_support_retry(app, body):
    """Close only a machine-checkable source retry backed by a newer real run."""
    app.idle()
    entries=load_support_register(app)
    entry=next((e for e in entries if e.get("report_id")==body.get("report_id")),None)
    if not entry or not entry.get("installation") or not entry.get("retry_target"):
        raise ValueError("No recorded installation and source retry target.")
    target=entry["retry_target"]
    from nmdc_profiler.excel_bridge import load_latest_stage
    stage=load_latest_stage(app.state);run=stage.get("run_id","")
    if not run or run==target["run"]:raise ValueError("Run a new extraction before verifying the repair.")
    installation=entry["installation"]
    if "pre_install_run" not in installation or run==installation["pre_install_run"]:
        raise ValueError("Run a new extraction after installation before verifying the repair; older unbound installations must be reinstalled.")
    current=app.config/"parser_profiles.json"
    if not current.is_file() or hashlib.sha256(current.read_bytes()).hexdigest()!=installation["config_sha256"]:
        raise ValueError("Installed parser configuration changed; verify the currently installed configuration first.")
    folder=stage["stage_dir"]
    evidence_path=folder/"coverage-evidence.json"
    if not evidence_path.is_file():raise ValueError("No run-bound mapped coverage evidence.")
    evidence=json.loads(evidence_path.read_text(encoding="utf-8"))
    cfg=json.loads((folder/"stage_config_hashes.json").read_text(encoding="utf-8"))
    if evidence.get("run_id")!=run or cfg.get("parser_profiles.json")!=entry["installation"]["config_sha256"]:
        raise ValueError("Retry evidence does not match the installed configuration.")
    source=next((x for x in stage["manifest"]["files"] if x["relative_path"]==target["source"]),None)
    if not source or source.get("sha256")!=target["source_sha256"]:raise ValueError("Original source bytes changed; this retry cannot prove the parser repair.")
    workbook=next((x for x in evidence["workbooks"] if x["source_file"]==target["source"]),None)
    sheet=next((x for x in (workbook or {}).get("worksheets",[]) if x["worksheet"]==target["worksheet"]),None)
    if not sheet or sheet.get("status")!="MAPPED_VALUES_RECONCILED" or not sheet.get("extracted_events") or sheet.get("issues"):
        raise ValueError("Selected worksheet is not fully reconciled with extracted events.")
    if workbook.get("coverage_status")!="MAPPED_VALUES_RECONCILED":
        raise ValueError("Workbook still contains unresolved coverage issues.")
    routine={"SOURCE_NEW","SOURCE_CHANGED","PARSER_VERSION_CHANGED","CONFIG_CHANGED","CACHE_MISSING","SOURCE_REMOVED"}
    if any(f.get("source")==target["source"] and f.get("code") not in routine for f in stage.get("flags",[])):
        raise ValueError("Retry retains unresolved flags for this workbook.")
    entry["retry_verified"]=True;entry["status"]="verified_closed"
    entry["retry_evidence"]={"run":run,"coverage_sha256":hashlib.sha256(evidence_path.read_bytes()).hexdigest(),"records_sha256":hashlib.sha256((folder/"records.jsonl").read_bytes()).hexdigest(),"events":sheet["extracted_events"],"verified_at":_utc_now()}
    _save_support_register(app,entries)
    return entry
