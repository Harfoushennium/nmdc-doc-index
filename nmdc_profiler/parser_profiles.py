"""Structure-based modular parser profile registry (RC-NMDC-UX-001 R27).

Enables onboarding new workbook layouts via configuration/profile definitions
before resorting to isolated layout adapters or core parser changes.
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class ParserProfile:
    profile_id: str
    family: str
    description: str
    required_headers: tuple[str, ...]
    optional_headers: tuple[str, ...] = ()
    sheet_hints: tuple[str, ...] = ()
    priority: int = 100
    column_aliases: dict[str, tuple[str, ...]] = field(default_factory=dict)


DEFAULT_PROFILES: tuple[ParserProfile, ...] = (
    ParserProfile(
        profile_id="nmdc_methods_standard",
        family="METHODS",
        description="Standard NMDC Methods deliverable register with merged document/revision rows",
        required_headers=("Document No.", "Document Title"),
        optional_headers=("Revision", "Event Date", "Event Status", "Company Document No."),
        sheet_hints=("procedure", "method", "sketch", "drawing", "register"),
        priority=10,
    ),
    ParserProfile(
        profile_id="nmdc_tech_standard",
        family="TECH",
        description="Standard NMDC Technical deliverable register across disciplines",
        required_headers=("Document No.", "Document Title"),
        optional_headers=("Discipline", "Revision", "Event Date", "Event Status"),
        sheet_hints=("tech", "engineering", "deliverable", "master", "mdl"),
        priority=20,
    ),
)


def load_profiles(config_dir: str | Path | None = None) -> list[ParserProfile]:
    """Load built-in profiles merged with optional config/parser_profiles.json definitions."""
    profiles: dict[str, ParserProfile] = {p.profile_id: p for p in DEFAULT_PROFILES}
    if config_dir is not None:
        cfg_file = Path(config_dir) / "parser_profiles.json"
        if cfg_file.is_file():
            raw = json.loads(cfg_file.read_text(encoding="utf-8"))
            items = raw.get("profiles", []) if isinstance(raw, dict) else []
            for item in items:
                if not isinstance(item, dict) or not item.get("profile_id"):
                    continue
                req = tuple(str(x).strip() for x in item.get("required_headers", []) if str(x).strip())
                if not req:
                    continue
                profiles[str(item["profile_id"])] = ParserProfile(
                    profile_id=str(item["profile_id"]),
                    family=str(item.get("family", "ANY")).upper(),
                    description=str(item.get("description", "")),
                    required_headers=req,
                    optional_headers=tuple(str(x).strip() for x in item.get("optional_headers", []) if str(x).strip()),
                    sheet_hints=tuple(str(x).strip().lower() for x in item.get("sheet_hints", []) if str(x).strip()),
                    priority=int(item.get("priority", 50)),
                    column_aliases={
                        str(k): tuple(str(v) for v in vals)
                        for k, vals in (item.get("column_aliases") or {}).items()
                        if isinstance(vals, list)
                    },
                )
    return sorted(profiles.values(), key=lambda p: (p.priority, p.profile_id))


def match_profile(
    headers: list[str],
    sheet_name: str = "",
    profiles: list[ParserProfile] | None = None,
) -> dict[str, Any] | None:
    """Select the highest-priority structure-matching profile by header presence and sheet hints."""
    active = profiles if profiles is not None else list(DEFAULT_PROFILES)
    norm_headers = {str(h).strip().casefold() for h in headers if str(h).strip()}
    sheet_low = str(sheet_name or "").strip().casefold()

    best_score = -1
    best_profile: ParserProfile | None = None
    for prof in active:
        req_matched = 0
        for req in prof.required_headers:
            aliases = (req,) + prof.column_aliases.get(req, ())
            if any(a.strip().casefold() in norm_headers for a in aliases):
                req_matched += 1
        if req_matched < len(prof.required_headers):
            continue
        opt_matched = sum(
            1
            for opt in prof.optional_headers
            if any(a.strip().casefold() in norm_headers for a in ((opt,) + prof.column_aliases.get(opt, ())))
        )
        hint_bonus = 2 if any(h in sheet_low for h in prof.sheet_hints) else 0
        score = req_matched * 10 + opt_matched * 2 + hint_bonus - prof.priority // 20
        if score > best_score:
            best_score = score
            best_profile = prof

    if best_profile is None:
        return None
    return {
        "profile_id": best_profile.profile_id,
        "family": best_profile.family,
        "description": best_profile.description,
        "score": best_score,
    }
