"""Stable logical source identities for the existing verified local mirror.

The primary DATA root retains its historical relative paths. Additional roots
are namespaced by canonical path. No link or copy is created in original DATA.
"""
from __future__ import annotations

import hashlib
import os
import re
from pathlib import Path

PREFIX = "__nmdc_root_"
_NAMESPACE = re.compile(r"^__nmdc_root_[0-9a-f]{24}$")


def root_namespace(root: Path) -> str:
    canonical = os.path.normcase(str(Path(root).resolve()))
    return PREFIX + hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:24]


def scope_map(primary: Path, additional=()) -> dict[str, str]:
    roots = [Path(p).resolve(strict=True) for p in (primary, *additional)]
    result = {}
    for i, root in enumerate(roots):
        if not root.is_dir():
            raise ValueError(f"Source folder is unavailable: {root}")
        if any(root == old or root in old.parents or old in root.parents for old in roots[:i]):
            raise ValueError("Selected source folders overlap.")
        key = "" if i == 0 else root_namespace(root)
        if key in result:
            raise ValueError("Source namespace collision.")
        result[key] = str(root)
    return result


def unqualified_parts(parts):
    """Used only for family detection; record and cache identities stay qualified."""
    return parts[1:] if parts and _NAMESPACE.fullmatch(parts[0]) else parts


def inventory(primary: Path, additional=()):
    mapping = scope_map(primary, additional)
    rows = []
    seen = set()
    for prefix, root_string in mapping.items():
        root = Path(root_string)
        for path in root.rglob("*"):
            if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xlsm"} or path.name.startswith("~$"):
                continue
            relative = path.relative_to(root)
            if relative.parts[0].casefold().startswith(PREFIX):
                raise ValueError("Source contains a reserved NMDC namespace folder.")
            if not path.resolve().is_relative_to(root):
                raise ValueError("Source workbook resolves outside its selected folder.")
            key = (prefix + "/" if prefix else "") + relative.as_posix()
            if key.casefold() in seen:
                raise ValueError("Case-insensitive source identity collision: " + key)
            seen.add(key.casefold())
            rows.append((key, path))
    return sorted(rows, key=lambda row: row[0].casefold())


def original_location(identity: str, manifest: dict):
    """Resolve a staged/approved identity using its pinned manifest, not live settings."""
    if not identity:
        return "", ""
    relative = Path(identity)
    if relative.is_absolute() or not relative.parts or ".." in relative.parts:
        raise ValueError("Invalid source identity.")
    prefix = relative.parts[0]
    mapping = manifest.get("source_roots", {})
    if _NAMESPACE.fullmatch(prefix):
        if prefix not in mapping or len(relative.parts) < 2:
            raise ValueError("Source namespace is not present in the approved manifest.")
        return mapping[prefix], Path(*relative.parts[1:]).as_posix()
    return mapping.get("", manifest.get("data_dir", "")), relative.as_posix()
