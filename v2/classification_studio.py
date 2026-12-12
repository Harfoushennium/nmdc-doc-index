"""Guided Classification Studio: 7 deterministic detection methods, REV24 multi-keyword rules,
reusable search lists, completeness decisions, and dynamic output columns (T03 / R10-R15).
Zero routine LLM dependency."""
from __future__ import annotations

import base64
import csv
import zipfile
import hashlib
import io
import json
import re
from collections import Counter
from pathlib import Path

DETECTION_METHODS = (
    "search_list",
    "conditional_rules",
    "pattern",
    "direct",
    "derived",
    "manual",
    "combined",
)
OPERATORS = (
    "CONTAINS_ANY",
    "CONTAINS_ALL",
    "CONTAINS_NONE",
    "EQUALS_ANY",
    "STARTS_WITH_ANY",
    "ENDS_WITH_ANY",
)
NAMED_PATTERNS = {
    "diameter": r"\b(\d{1,3}(?:\.\d+)?\s*(?:inch|in|\"))\b",
    "doc_code": r"\b([A-Z0-9]{2,6}-[A-Z]{2,5}-\d{2,6})\b",
    "year": r"\b((?:19|20)\d{2})\b",
    "revision": r"\b(?:REV(?:ISION)?[\s._-]*)([A-Z0-9]{1,4})\b",
}
MANDATORY_PROTECTED = {
    "project no.",
    "document no.",
    "document title",
    "latest revision",
    "global_document_key",
    "source file",
    "source sheet",
    "source row",
}


def default_studio_config() -> dict:
    return {
        "schema": 1,
        "search_lists": [],
        "fields": [],
        "decisions": {},  # field_id -> {doc_key: {action, value, reason, fingerprint}}
    }


def load_studio(config_dir: Path) -> dict:
    path = config_dir / "classification_studio.json"
    if not path.is_file():
        return default_studio_config()
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("Invalid classification configuration; restore a verified version.")
    base = default_studio_config()
    base.update(data)
    validate_studio(base)
    return base


def save_studio(config_dir: Path, studio: dict) -> dict:
    validate_studio(studio)
    config_dir.mkdir(parents=True, exist_ok=True)
    path = config_dir / "classification_studio.json"
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(studio, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(path)
    return studio


def parse_terms(raw) -> list[str]:
    """Parse pasted comma/semicolon/newline terms while preserving multi-word phrases."""
    if isinstance(raw, list):
        items = [str(x).strip() for x in raw]
    else:
        items = [x.strip() for x in re.split(r"[,;\r\n]+", str(raw or ""))]
    return [t for t in dict.fromkeys(items) if t]


def validate_search_list(entry: dict) -> dict:
    if not isinstance(entry, dict):
        raise ValueError("Search list entry must be an object.")
    list_id = str(entry.get("id") or "").strip()
    name = str(entry.get("name") or "").strip()
    if not list_id or not name:
        raise ValueError("Search list requires non-empty id and name.")
    items = entry.get("items", [])
    if not isinstance(items, list):
        raise ValueError("Search list items must be a list.")
    seen_terms: dict[str, str] = {}
    cleaned_items = []
    for item in items:
        canonical = str(item.get("canonical") or "").strip()
        if not canonical:
            raise ValueError("Search list item requires a canonical value.")
        aliases = parse_terms(item.get("aliases", []))
        for term in [canonical, *aliases]:
            k = term.casefold()
            if k in seen_terms and seen_terms[k] != canonical:
                raise ValueError(f"Canonical/alias collision on '{term}' between '{seen_terms[k]}' and '{canonical}'.")
            seen_terms[k] = canonical
        cleaned_items.append({"canonical": canonical, "aliases": aliases})
    return {"id": list_id, "name": name, "items": cleaned_items}


def import_search_list_text(text: str, list_id: str, name: str) -> dict:
    """Import pasted text/CSV (canonical, alias1; alias2 per line) with collision validation."""
    items = []
    reader = csv.reader(io.StringIO(text.strip()))
    for row in reader:
        if not row or not any(c.strip() for c in row):
            continue
        canonical = row[0].strip()
        if canonical.casefold() in ("canonical", "official", "name", "value") and len(row) > 1 and "alias" in row[1].casefold():
            continue
        aliases = parse_terms(";".join(row[1:])) if len(row) > 1 else []
        items.append({"canonical": canonical, "aliases": aliases})
    return validate_search_list({"id": list_id, "name": name, "items": items})


def import_search_list_xlsx(encoded, list_id, name, worksheet=""):
    """Read an explicitly selected small .xlsx without running formulas/macros."""
    from . import workbook_patch as x
    if not isinstance(encoded,str) or len(encoded)>1_700_000:
        raise ValueError("Search-list workbook is too large; use CSV or paste smaller lists.")
    try:
        raw=base64.b64decode(encoded,validate=True)
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            infos=z.infolist()
            if len(infos)>500 or sum(i.file_size for i in infos)>16*1024*1024 or len({i.filename for i in infos})!=len(infos):
                raise ValueError("Unsupported search-list workbook size or structure.")
            sheets=x._sheet_parts(z)
            if not sheets:raise ValueError("Workbook has no worksheets.")
            if not worksheet and len(sheets)>1:return {"worksheets":list(sheets)}
            if worksheet and worksheet not in sheets:raise ValueError("Unknown worksheet.")
            sheet=worksheet or next(iter(sheets))
            strings=x._strings(z)
            root=x._xml(z,sheets[sheet])
            rows=[]
            for row in root.findall(".//"+x.M+"row"):
                cells=row.findall(x.M+"c")
                if any(c.find(x.M+"f") is not None for c in cells):
                    raise ValueError("Formula cells are unsupported in a search-list import. Paste values first.")
                if len(cells)>100 or len(rows)>=10000:raise ValueError("Search-list row or column limit exceeded.")
                values={c.get("r",""):x._value(c,strings)[1] for c in cells}
                canonical=next((v for a,v in values.items() if re.fullmatch(r"A[0-9]+",a)),"")
                if not canonical.strip():
                    if any(v.strip() for v in values.values()):raise ValueError("Each alias row needs a canonical name in column A.")
                    continue
                aliases=[v for a,v in values.items() if not re.fullmatch(r"A[0-9]+",a)]
                rows.append([canonical,*aliases])
            out=io.StringIO();csv.writer(out).writerows(rows)
            result=import_search_list_text(out.getvalue(),list_id,name)
            if not result["items"]:raise ValueError("Selected worksheet contains no reusable names.")
            return result
    except (zipfile.BadZipFile,KeyError,IndexError,TypeError) as exc:
        raise ValueError("Invalid search-list workbook.") from exc


def ordered_enabled_fields(studio):
    fields=sorted((f for f in studio.get("fields",[]) if f.get("enabled",True)),key=lambda f:int(f.get("position",100)))
    by_id={f["id"]:f for f in fields}
    by_heading={str(f.get("heading") or f["name"]):f["id"] for f in studio.get("fields",[])}
    done=set();visiting=set();out=[]
    def visit(f):
        fid=f["id"]
        if fid in done:return
        if fid in visiting:raise ValueError("Circular dependency detected in classification field: "+fid)
        visiting.add(fid)
        refs=set(f.get("search_fields",[]))
        if f.get("source_field"):refs.add(f["source_field"])
        refs.update(c.get("field") for c in f.get("applicability_conditions",[]))
        for rule in f.get("rules",[]):
            refs.update(c.get("field") for c in [*rule.get("conditions",[]),*rule.get("exclusions",[])])
        deps=set(f.get("depends_on",[]))|{by_heading[r] for r in refs if r in by_heading}
        for dep in sorted(deps):
            if dep not in by_id:raise ValueError("Classification dependency is missing or disabled: "+str(dep))
            visit(by_id[dep])
        visiting.remove(fid);done.add(fid);out.append(f)
    for f in fields:visit(f)
    return out


def with_draft_field(studio, field):
    """Keep tie order for equal Excel positions and the same inputs to manual decisions."""
    fields = list(studio.get("fields", []))
    for index, existing in enumerate(fields):
        if existing.get("id") == field.get("id"):
            fields[index] = field
            break
    else:
        fields.append(field)
    return dict(studio, fields=fields)


def evaluate_with_dependencies(rows, field, studio):
    working=[dict(r) for r in rows]
    for prior in ordered_enabled_fields(studio):
        result=evaluate_field(working,prior,studio)
        if prior["id"]==field["id"]:return result
        values={r["doc_key"]:r["value"] for r in result["rows"]}
        for row in working:
            key=str(row.get("Global_Document_Key") or row.get("Global Document Key") or row.get("Document No.") or "")
            row[result["heading"]]=values.get(key,"")
    return evaluate_field(working,field,studio)


def _validate_pattern(pattern_name: str, custom_regex: str) -> re.Pattern:
    if pattern_name and pattern_name in NAMED_PATTERNS:
        return re.compile(NAMED_PATTERNS[pattern_name], re.IGNORECASE)
    if not custom_regex:
        raise ValueError("Pattern extraction requires a named pattern or custom regex.")
    if len(custom_regex) > 250:
        raise ValueError("Custom regex exceeds maximum safe length (250).")
    if "(?" in custom_regex and not custom_regex.startswith("(?:"):
        raise ValueError("Unsupported advanced regex construct; use simple standard patterns.")
    try:
        return re.compile(custom_regex, re.IGNORECASE)
    except re.error as exc:
        raise ValueError(f"Invalid pattern regex: {exc}") from exc


def validate_studio(studio: dict) -> None:
    if not isinstance(studio, dict):
        raise ValueError("Studio config must be a JSON object.")
    from nmdc_profiler.extractor import OUTPUT_FIELDS
    from v2.custom_fields import DOC_COLUMNS
    from v2.excel_multisheet import INDEX_BASE_FIELDS, REVISION_BASE_FIELDS, TRANSACTION_BASE_FIELDS
    protected=MANDATORY_PROTECTED|{str(k).casefold() for k in (*OUTPUT_FIELDS,*DOC_COLUMNS,*INDEX_BASE_FIELDS,*REVISION_BASE_FIELDS,*TRANSACTION_BASE_FIELDS)}
    lists = studio.get("search_lists", [])
    list_ids = set()
    for sl in lists:
        clean = validate_search_list(sl)
        if clean["id"] in list_ids:
            raise ValueError(f"Duplicate search list id: {clean['id']}")
        list_ids.add(clean["id"])

    fields = studio.get("fields", [])
    seen_headings = set()
    field_ids = set()
    deps: dict[str, set[str]] = {}
    for f in fields:
        fid = str(f.get("id") or "").strip()
        name = str(f.get("name") or "").strip()
        heading = str(f.get("heading") or name).strip()
        method = str(f.get("method") or "").strip()
        if not fid or not name:
            raise ValueError("Classification field requires id and name.")
        if fid in field_ids:
            raise ValueError(f"Duplicate field id: {fid}")
        field_ids.add(fid)
        if heading.casefold() in seen_headings or heading.casefold() in protected or heading.casefold().startswith("__nmdc_"):
            raise ValueError(f"Duplicate or protected Excel heading: {heading}")
        seen_headings.add(heading.casefold())
        if method not in DETECTION_METHODS:
            raise ValueError(f"Unsupported detection method: {method}")
        if f.get("requirement","optional") not in ("optional","conditional","required"):
            raise ValueError("Invalid classification requirement.")
        if f.get("requirement")=="conditional" and not f.get("applicability_conditions"):
            raise ValueError("Define conditions for a conditionally required field.")
        if type(f.get("position",100)) is not int or f.get("position",100)<0:
            raise ValueError("Excel column position must be a nonnegative integer.")
        if method in ("search_list","combined","pattern") and not f.get("search_fields",["Document Title"]):
            raise ValueError("Select at least one source field to search.")
        if method in ("search_list", "combined") and f.get("search_list_id") not in list_ids:
            raise ValueError(f"Unknown search_list_id for field '{name}'.")
        if method == "pattern":
            _validate_pattern(str(f.get("pattern_name") or ""), str(f.get("custom_regex") or ""))
        if method in ("conditional_rules", "combined"):
            for rule in f.get("rules", []):
                for cond in rule.get("conditions", []):
                    if cond.get("operator") not in OPERATORS:
                        raise ValueError(f"Unsupported rule operator: {cond.get('operator')}")
        deps[fid] = set(f.get("depends_on", []))

    # Cycle detection for dependent classification fields (R12).
    visiting: set[str] = set()
    visited: set[str] = set()

    def dfs(node: str) -> None:
        if node in visiting:
            raise ValueError(f"Circular dependency detected in classification field: {node}")
        if node in visited:
            return
        visiting.add(node)
        for nxt in deps.get(node, set()):
            if nxt in field_ids:
                dfs(nxt)
        visiting.remove(node)
        visited.add(node)

    for fid in field_ids:
        dfs(fid)
    ordered_enabled_fields(studio)


def _eval_condition(row: dict, cond: dict) -> bool:
    field_name = str(cond.get("field") or "Document Title")
    text = str(row.get(field_name) or "")
    fold = text.casefold()
    terms = [t.casefold() for t in parse_terms(cond.get("terms", []))]
    op = str(cond.get("operator") or "CONTAINS_ANY")
    if not terms:
        return False
    if op == "CONTAINS_ANY":
        return any(t in fold for t in terms)
    if op == "CONTAINS_ALL":
        return all(t in fold for t in terms)
    if op == "CONTAINS_NONE":
        return all(t not in fold for t in terms)
    if op == "EQUALS_ANY":
        stripped = fold.strip()
        return any(stripped == t for t in terms)
    if op == "STARTS_WITH_ANY":
        return any(fold.startswith(t) for t in terms)
    if op == "ENDS_WITH_ANY":
        return any(fold.endswith(t) for t in terms)
    raise ValueError(f"Unsupported operator: {op}")


def _eval_rule(row: dict, rule: dict) -> bool:
    if not rule.get("enabled", True):
        return False
    conditions = rule.get("conditions", [])
    if not conditions:
        return False
    logic = str(rule.get("logic") or "AND").upper()
    results = [_eval_condition(row, c) for c in conditions]
    matched = any(results) if logic == "OR" else all(results)
    if not matched:
        return False
    exclusions = rule.get("exclusions", [])
    for ex in exclusions:
        if _eval_condition(row, ex):
            return False
    return True


def _match_search_list(row: dict, search_list: dict, search_fields: list[str]) -> tuple[str, list[str]]:
    haystack = " | ".join(str(row.get(col) or "") for col in (search_fields or ["Document Title"]))
    found: list[str] = []
    evidence: list[str] = []
    for item in search_list.get("items", []):
        canonical = item["canonical"]
        for term in [canonical, *item.get("aliases", [])]:
            pat = re.compile(r"(?<!\w)" + re.escape(term) + r"(?!\w)", re.IGNORECASE)
            if pat.search(haystack):
                if canonical not in found:
                    found.append(canonical)
                    evidence.append(f"Matched '{term}' -> '{canonical}'")
                break
    return "; ".join(found), evidence


def _apply_derived(row: dict, field: dict) -> str:
    src = str(row.get(str(field.get("source_field") or "Document Title")) or "")
    op = str(field.get("derived_op") or "trim").lower()
    if op == "uppercase":
        return src.upper()
    if op == "lowercase":
        return src.lower()
    if op == "trim":
        return src.strip()
    if op == "year":
        m = re.search(r"\b((?:19|20)\d{2})\b", src)
        return m.group(1) if m else ""
    if op == "month":
        m = re.search(r"\b(?:19|20)\d{2}-(\d{2})\b", src)
        return m.group(1) if m else ""
    if op == "prefix":
        n = int(field.get("derived_arg") or 4)
        return src[:n]
    if op == "suffix":
        n = int(field.get("derived_arg") or 4)
        return src[-n:] if n > 0 else ""
    raise ValueError(f"Unsupported derived operation: {op}")


def _row_fingerprint(row: dict, field: dict, studio: dict) -> str:
    # Bind decisions to all evaluated input fields, the complete field definition,
    # and actual search-list content, not merely its stable ID.
    linked_list = next((sl for sl in studio.get("search_lists", [])
                        if sl.get("id") == field.get("search_list_id")), None)
    evaluated = {k:v for k,v in field.items() if k not in ("name","heading","position","include_excel","blank_display")}
    payload = {"row": row, "field": evaluated, "search_list": linked_list}
    return hashlib.sha256(json.dumps(payload, sort_keys=True, ensure_ascii=False,
                                     default=str).encode("utf-8")).hexdigest()


def evaluate_field(rows: list[dict], field: dict, studio: dict) -> dict:
    """Evaluate one classification field across all document rows with completeness, conflicts, and evidence."""
    lists_by_id = {sl["id"]: sl for sl in studio.get("search_lists", [])}
    decisions = studio.get("decisions", {}).get(field["id"], {})
    method = field["method"]
    req_mode = str(field.get("requirement") or "optional").lower()  # required | conditional | optional
    applicability = field.get("applicability_conditions", [])
    conflict_mode = str(field.get("conflict_mode") or "flag").lower()  # flag | first_priority
    blank_display = str(field.get("blank_display") or "")

    found_count = 0
    valid_blank_count = 0
    missing_required_count = 0
    conflict_count = 0
    stale_count = 0
    applicable_count = 0
    results = []
    distribution = Counter()
    rules = field.get("rules", []) if method in ("conditional_rules", "combined") else []
    # Count matches before manual decisions and priority resolution so users can
    # see overlapping rules, including rules that lose a priority conflict.
    rule_counts = [0] * len(rules)

    for row in rows:
        doc_key = str(row.get("Global_Document_Key") or row.get("Global Document Key") or row.get("Document No.") or "")
        applicable = True
        if req_mode == "conditional" and applicability:
            applicable = all(_eval_condition(row, c) for c in applicability)
        if applicable:
            applicable_count += 1

        value = ""
        evidence: list[str] = []
        conflict = False
        stale = False

        if method == "search_list":
            value, evidence = _match_search_list(row, lists_by_id[field["search_list_id"]], field.get("search_fields", ["Document Title"]))
        elif method == "conditional_rules":
            ordered_rules = sorted(enumerate(rules), key=lambda item: int(item[1].get("priority", 100)))
            matched_rules = []
            for index, rule in ordered_rules:
                if _eval_rule(row, rule):
                    rule_counts[index] += 1
                    matched_rules.append(rule)
            unique_vals = list(dict.fromkeys(str(r.get("assigned_value") or "").strip() for r in matched_rules if str(r.get("assigned_value") or "").strip()))
            if len(unique_vals) > 1 and conflict_mode == "flag":
                conflict = True
                evidence = [f"Conflict between rules: {', '.join(unique_vals)}"]
            elif unique_vals:
                value = unique_vals[0]
                evidence = [f"Matched rule -> '{value}'"]
        elif method == "pattern":
            pat = _validate_pattern(str(field.get("pattern_name") or ""), str(field.get("custom_regex") or ""))
            haystack = " | ".join(str(row.get(c) or "") for c in (field.get("search_fields") or ["Document Title"]))
            matches = [m.group(1) if m.groups() else m.group(0) for m in pat.finditer(haystack)]
            unique = list(dict.fromkeys(x.strip() for x in matches if x.strip()))
            if unique:
                value = "; ".join(unique)
                evidence = [f"Pattern matched: {value}"]
        elif method == "direct":
            src_col = str(field.get("source_field") or "Document Title")
            value = str(row.get(src_col) or "").strip()
            if value:
                evidence = [f"Direct from {src_col}"]
        elif method == "derived":
            value = _apply_derived(row, field)
            if value:
                evidence = [f"Derived ({field.get('derived_op')})"]
        elif method == "manual":
            pass
        elif method == "combined":
            matches = [_eval_rule(row, r) for r in rules]
            for index, matched in enumerate(matches):
                if matched:rule_counts[index] += 1
            gate_ok = not rules or any(matches)
            if gate_ok:
                value, evidence = _match_search_list(row, lists_by_id[field["search_list_id"]], field.get("search_fields", ["Document Title"]))

        # Apply persisted manual / valid-blank decision and check staleness.
        fp = _row_fingerprint(row, field, studio)
        dec = decisions.get(doc_key)
        status = "FOUND" if value else "BLANK"
        if dec:
            action = dec.get("action")
            invalid = (not str(dec.get("reason") or "").strip()
                       or action not in ("assign", "accept_blank")
                       or (action == "assign" and not str(dec.get("value") or "").strip())
                       or (action == "accept_blank" and applicable and req_mode in ("required", "conditional")))
            if dec.get("fingerprint") != fp or invalid:
                stale = True
                stale_count += 1
                status = "STALE_DECISION"
                evidence.append("Decision lacks evidence, is no longer applicable, or its source/rule changed; review required.")
            elif dec.get("action") == "assign":
                value = str(dec.get("value") or "").strip()
                conflict = False
                status = "MANUAL_ASSIGNED"
                evidence.append(f"Manual decision: {dec.get('reason') or 'verified'}")
            elif dec.get("action") == "accept_blank":
                value = blank_display
                conflict = False
                status = "VALID_BLANK"
                evidence.append(f"Accepted blank: {dec.get('reason') or 'not applicable'}")

        if conflict:
            status = "CONFLICT"
            conflict_count += 1
        elif status in ("FOUND", "MANUAL_ASSIGNED"):
            found_count += 1
            distribution[value] += 1
        elif status == "VALID_BLANK":
            valid_blank_count += 1
            distribution["(Valid blank)"] += 1
        elif status == "BLANK" and applicable and req_mode in ("required", "conditional"):
            status = "MISSING_REQUIRED"
            missing_required_count += 1

        blocking = status in ("MISSING_REQUIRED", "CONFLICT", "STALE_DECISION")
        results.append({
            "doc_key": doc_key,
            "document_no": row.get("Document No.", ""),
            "document_title": row.get("Document Title", ""),
            "source_file": row.get("Source File", ""),
            "project_no": row.get("Project No.", ""),
            "source_family": row.get("Source Family", ""),
            "discipline": row.get("Discipline", ""),
            "category": row.get("Category", ""),
            "subcategory": row.get("Subcategory", ""),
            "applicable": applicable,
            "value": value,
            "status": status,
            "blocking": blocking,
            "evidence": evidence,
            "fingerprint": fp,
        })

    resolved = found_count + valid_blank_count
    completion_pct = round((resolved / len(rows)) * 100, 1) if rows else 100.0
    return {
        "field_id": field["id"],
        "name": field["name"],
        "heading": field.get("heading") or field["name"],
        "method": method,
        "requirement": req_mode,
        "applicable": applicable_count,
        "found": found_count,
        "valid_blanks": valid_blank_count,
        "missing_required": missing_required_count,
        "conflicts": conflict_count,
        "stale_decisions": stale_count,
        # One document may have both conflicting rules and an outdated decision.
        "blocking_count": sum(r["blocking"] for r in results),
        "completion_pct": completion_pct,
        "distribution": [{"value": k, "count": v} for k, v in distribution.most_common(50)],
        "rule_matches": [{"index": i, "priority": int(rule.get("priority",100)), "enabled": rule.get("enabled",True), "count": rule_counts[i]} for i,rule in enumerate(rules)],
        "rows": results,
    }


def enrich_documents(rows: list[dict], studio: dict) -> tuple[list[dict], list[dict]]:
    """Enrich document rows with enabled studio fields in order (preserving 1 row per document)."""
    summaries = []
    for field in ordered_enabled_fields(studio):
        if not field.get("enabled", True):
            continue
        ev = evaluate_field(rows, field, studio)
        heading = ev["heading"]
        by_key = {r["doc_key"]: r["value"] for r in ev["rows"]}
        for row in rows:
            dk = str(row.get("Global_Document_Key") or row.get("Global Document Key") or row.get("Document No.") or "")
            row[heading] = by_key.get(dk, "")
        summaries.append({k: v for k, v in ev.items() if k != "rows"})
    return rows, summaries
