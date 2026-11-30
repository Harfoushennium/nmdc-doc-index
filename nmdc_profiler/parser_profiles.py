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
    layout_kind: str = "legacy"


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
                    layout_kind=str(item.get("layout_kind","legacy")),
                    column_aliases={
                        str(k): tuple(str(v) for v in vals)
                        for k, vals in (item.get("column_aliases") or {}).items()
                        if isinstance(vals, list)
                    },
                )
    for profile in profiles.values():
        if profile.layout_kind not in ("legacy","flat_event"):
            raise ValueError(f"Unknown parser layout: {profile.layout_kind}")
        if profile.layout_kind=="flat_event":
            validate_flat_profile(profile)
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


# Explicit adapter contract: one header row, one transaction group per data
# row. Other structures continue to use the established legacy parser.
FLAT_FIELDS={"Document No.":"Document No.","Document Title":"Document Title",
             "Company Document No.":"Company Document No.","Revision":"Revision",
             "Event Date":"Date","Event Reference":"Reference","Event Status":"Status"}
IDENTITY_FIELDS={"Document No.","Document Title","Revision"}


def _header(text):
    return " ".join(str(text).strip().casefold().split())


def validate_flat_profile(profile):
    if profile.family not in ("METHODS","TECH","ANY"):
        raise ValueError("Invalid parser profile source family.")
    if not IDENTITY_FIELDS<=set(profile.required_headers) or not set(profile.required_headers)<=set(FLAT_FIELDS):
        raise ValueError("Flat parser profile must explicitly require Document No., Document Title and Revision.")
    if not set(profile.column_aliases)<=set(FLAT_FIELDS) or not set(profile.optional_headers)<=set(FLAT_FIELDS):
        raise ValueError("Unrecognized canonical field in flat parser profile.")
    aliases={}
    for canonical in FLAT_FIELDS:
        for value in (canonical, *profile.column_aliases.get(canonical,())):
            token=_header(value)
            if not token:raise ValueError("Empty header alias.")
            if token in aliases and aliases[token]!=canonical:
                raise ValueError("Ambiguous parser profile alias: "+value)
            aliases[token]=canonical
    return aliases


def mapped_header(profile, cells):
    aliases=validate_flat_profile(profile)
    matches={}
    for col,value in cells.items():
        field=aliases.get(_header(value))
        if field:matches.setdefault(field,[]).append(int(col))
    if not set(profile.required_headers)<=set(matches):return None
    if any(len(cols)!=1 for cols in matches.values()):
        raise ValueError("Duplicate mapped header in complete parser signature.")
    return {field:cols[0] for field,cols in matches.items()}


def select_flat_profile(profiles,family,sheet_name,header_rows):
    """Match only complete, unambiguous single-row header signatures."""
    candidates=[]
    for profile in profiles:
        if profile.layout_kind!="flat_event" or profile.family not in (family,"ANY"):
            continue
        if profile.sheet_hints and not any(h in sheet_name.casefold() for h in profile.sheet_hints):
            continue
        matches=[]
        for row,cells in header_rows.items():
            if row>60:continue
            columns=mapped_header(profile,cells)
            if columns:matches.append((row,columns))
        if len(matches)>1:
            raise ValueError("Multiple matching header rows for profile "+profile.profile_id)
        if matches:candidates.append((profile,*matches[0]))
    if len(candidates)>1:
        raise ValueError("Multiple parser profiles match this worksheet; narrow the profile signatures.")
    return candidates[0] if candidates else None


def adapt_flat_model(model,profile):
    """Translate only mapped header labels in a private model copy.

    All original cell coordinates, source links, exact merge ranges and data
    values remain unchanged. Extra labelled columns are retained as metadata.
    """
    from dataclasses import replace
    from .extractor import Layout
    header_rows={}
    for (row,col),value in model.cells.items():
        if row<=60:header_rows.setdefault(row,{})[col]=value
    match=select_flat_profile([profile],model.source_family,model.sheet_name,header_rows)
    if not match:
        raise ValueError("Configured profile no longer matches worksheet structure.")
    _,header,columns=match
    if header>=model.max_row:
        raise ValueError("Matched profile has no data rows; verify empty register.")
    # Do not silently drop unlabeled source cells or non-register blocks.
    used={col for (row,col),value in model.cells.items() if row>header and str(value).strip()}
    mapped=set(columns.values())
    extras=sorted(used-mapped)
    if any(not model.cells.get((header,c),"").strip() for c in extras):
        raise ValueError("Data exists under an unmapped blank header; extend the parser profile.")
    cells=dict(model.cells)
    for field,col in columns.items():cells[(header,col)]=FLAT_FIELDS[field]
    event_cols=tuple(columns[k] for k in ("Event Date","Event Reference","Event Status") if k in columns)
    layout=Layout(header,header,header+1,columns["Document Title"],columns["Document No."],columns.get("Company Document No."),columns["Revision"],(("TRANSACTION",event_cols),) if event_cols else (),tuple(extras))
    return replace(model,cells=cells),layout
