"""Multi-sheet macro-free Excel workbook generator and capacity planner (RC-NMDC-UX-001 R19-R21)."""
from __future__ import annotations

import hashlib
import io
import json
import re
import zipfile
from collections import defaultdict
from datetime import datetime
from typing import Any, Callable

import xlsxwriter

MAX_EXCEL_ROWS = 1_048_575
MAX_EXCEL_COLS = 16_384
MAX_EXCEL_LINKS = 65_530
LINK_FIELDS = ("Document Link", "Source Workbook Path")
DATE_FIELDS = ("Event Date", "Latest Event Date", "Source Modified Date")

INDEX_BASE_FIELDS = [
    "Project No.",
    "Source Family",
    "Discipline",
    "Category",
    "Subcategory",
    "Document No.",
    "Document Title",
    "Company Document No.",
    "Latest Revision",
    "Latest Event Date",
    "Latest Event Status",
    "Original Worksheet",
    "Original Section",
    "Revision Count",
    "Event Count",
    "Document Link",
    "Source File",
    "Source Sheet",
    "Source Row",
    "Source Cell",
    "Original_Hyperlink_Target",
    "Source Workbook Path",
    "Global_Document_Key",
]

REVISION_BASE_FIELDS = [
    "Project No.",
    "Source Family",
    "Document No.",
    "Document Title",
    "Revision",
    "Revision Event Count",
    "Original Worksheet",
    "Original Section",
    "Latest Event Date",
    "Latest Event Status",
    "Document Link",
    "Source File",
    "Source Sheet",
    "Source Row",
    "Source Cell",
    "Original_Hyperlink_Target",
    "Source Workbook Path",
    "Global_Document_Key",
    "Revision_Key",
]

TRANSACTION_BASE_FIELDS = [
    "Event_Key",
    "Global_Document_Key",
    "Revision_Key",
    "Project No.",
    "Source Family",
    "Discipline",
    "Category",
    "Subcategory",
    "Document No.",
    "Document Title",
    "Company Document No.",
    "Revision",
    "Event Type",
    "Event Date",
    "Event Reference",
    "Event Status",
    "Event Values JSON",
    "Original Worksheet",
    "Original Section",
    "Source Modified Date",
    "Document Link",
    "Original_Hyperlink_Target",
    "Source File",
    "Source Sheet",
    "Source Row",
    "Source Cell",
    "Source Workbook Path",
]

_MILESTONE_RANK = {
    "IFR": 10,
    "IFI": 15,
    "IFA": 20,
    "IFB": 25,
    "IFD": 30,
    "IFC": 40,
    "AFU": 45,
    "AFC": 50,
    "IFU": 55,
    "ASB": 60,
    "AS-BUILT": 60,
    "ASBUILT": 60,
    "FINAL": 65,
}


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def _canonical_doc_key(row: dict[str, Any]) -> str:
    return str(
        row.get("Global_Document_Key")
        or row.get("Global Document Key")
        or f"{row.get('Project No.', '')}|{row.get('Document No.', '')}"
    )


def _canonical_rev_key(row: dict[str, Any]) -> str:
    return str(
        row.get("Revision_Key")
        or row.get("Revision Key")
        or f"{_canonical_doc_key(row)}|{row.get('Revision', '')}"
    )


def _canonical_event_key(row: dict[str, Any], index: int = 0) -> str:
    return str(
        row.get("Event_Key")
        or row.get("Event Key")
        or f"{_canonical_rev_key(row)}|{row.get('Event Date', '')}|{index}"
    )


def _parse_iso_date(value: Any) -> datetime | None:
    if not isinstance(value, str) or len(value) != 10:
        return None
    try:
        dt = datetime.strptime(value, "%Y-%m-%d")
        return dt if dt.year >= 1900 else None
    except ValueError:
        return None


def revision_sort_key(revision: Any) -> tuple[str, tuple[Any, ...]]:
    """Classify a revision token into a deterministic family and sort tuple."""
    raw = _clean_text(revision).strip()
    if not raw:
        return ("empty", (0, ""))
    cleaned = re.sub(r"^(?:REV\.?|REVISION|R)\s*[-_:]?\s*", "", raw, flags=re.IGNORECASE).strip()
    upper = cleaned.upper()
    if upper in _MILESTONE_RANK:
        return ("milestone", (_MILESTONE_RANK[upper], upper))
    if re.fullmatch(r"\d+", upper):
        return ("numeric", (int(upper), len(upper), upper))
    m_num_alpha = re.fullmatch(r"(\d+)([A-Z]+)", upper)
    if m_num_alpha:
        return ("numeric_alpha", (int(m_num_alpha.group(1)), m_num_alpha.group(2)))
    if re.fullmatch(r"[A-Z]+", upper):
        return ("alpha", (len(upper), upper))
    m_alpha_num = re.fullmatch(r"([A-Z]+)(\d+)", upper)
    if m_alpha_num:
        return ("alpha_numeric", (len(m_alpha_num.group(1)), m_alpha_num.group(1), int(m_alpha_num.group(2))))
    return ("other", (upper,))


def resolve_latest_revision(revisions: list[dict[str, Any]]) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    """Select the latest applicable revision deterministically and report ambiguity if mixed formats conflict."""
    if not revisions:
        return None, []
    if len(revisions) == 1:
        return revisions[0], []

    families = set()
    parsed = []
    for idx, rev in enumerate(revisions):
        fam, token_key = revision_sort_key(rev.get("Revision", ""))
        if fam != "empty":
            families.add(fam)
        date_str = _clean_text(rev.get("Latest Event Date") or rev.get("Event Date") or "")
        parsed.append((idx, fam, token_key, date_str, rev))

    flags: list[dict[str, Any]] = []
    # An unlabelled transaction has no semantic rank. In particular, its
    # sentinel must never be compared with the numeric token for 0 or 00.
    labelled = [p for p in parsed if p[1] != "empty"]
    if labelled and len(labelled) < len(parsed):
        best, flags = resolve_latest_revision([p[4] for p in labelled])
        flags.append({
            "code": "AMBIGUOUS_REVISION_ORDER",
            "Global_Document_Key": _canonical_doc_key(best),
            "Document No.": best.get("Document No.", ""),
            "revisions": [str(r.get("Revision", "")) for r in revisions],
            "selected": str(best.get("Revision", "")),
            "reason": "Unlabelled revision retained in history. Verify the latest labelled revision.",
        })
        return best, flags
    non_empty_dates = [p[3] for p in parsed if re.fullmatch(r"\d{4}-\d{2}-\d{2}", p[3])]
    all_dated = len(non_empty_dates) == len(parsed) and len(set(non_empty_dates)) == len(parsed)

    # Check if mixed revision families exist and whether date order conflicts with token order.
    if len(families) > 1 or "other" in families:
        if all_dated:
            best = max(parsed, key=lambda p: (p[3], p[0]))
            # Flag ambiguity when mixed formats exist so reviewer can confirm chronology.
            flags.append({
                "code": "AMBIGUOUS_REVISION_ORDER",
                "Global_Document_Key": _canonical_doc_key(best[4]),
                "Document No.": best[4].get("Document No.", ""),
                "revisions": [str(r.get("Revision", "")) for r in revisions],
                "selected": str(best[4].get("Revision", "")),
                "reason": "Mixed revision formats ordered by Latest Event Date; verify latest revision.",
            })
            return best[4], flags
        # Cannot cleanly order mixed families without complete unique dates.
        best = max(parsed, key=lambda p: (p[3], str(p[2]), p[0]))
        flags.append({
            "code": "AMBIGUOUS_REVISION_ORDER",
            "Global_Document_Key": _canonical_doc_key(best[4]),
            "Document No.": best[4].get("Document No.", ""),
            "revisions": [str(r.get("Revision", "")) for r in revisions],
            "selected": str(best[4].get("Revision", "")),
            "reason": "Mixed or non-standard revision formats without unambiguous chronology.",
        })
        return best[4], flags

    # Single coherent family: sort by semantic revision token, then date, then stable index.
    best_by_token = max(parsed, key=lambda p: (p[2], p[3], p[0]))
    if all_dated:
        best_by_date = max(parsed, key=lambda p: (p[3], p[0]))
        if best_by_date[0] != best_by_token[0]:
            flags.append({
                "code": "AMBIGUOUS_REVISION_ORDER",
                "Global_Document_Key": _canonical_doc_key(best_by_token[4]),
                "Document No.": best_by_token[4].get("Document No.", ""),
                "revisions": [str(r.get("Revision", "")) for r in revisions],
                "selected": str(best_by_token[4].get("Revision", "")),
                "reason": "Highest semantic revision differs from latest dated revision; verify chronology.",
            })
    return best_by_token[4], flags


def normalize_multisheet_datasets(
    events: list[dict[str, Any]],
    *,
    documents: list[dict[str, Any]] | None = None,
    revisions: list[dict[str, Any]] | None = None,
    dynamic_fields: list[str] | None = None,
) -> dict[str, Any]:
    """Derive coherent INDEX, REVISION HISTORY, and TRANSACTION HISTORY rows from canonical events."""
    dyn = [f for f in (dynamic_fields or []) if f]
    tx_rows: list[dict[str, Any]] = []
    by_rev: dict[str, list[dict[str, Any]]] = defaultdict(list)
    by_doc: dict[str, list[dict[str, Any]]] = defaultdict(list)

    for idx, ev in enumerate(events, 1):
        row = dict(ev)
        row["Global_Document_Key"] = _canonical_doc_key(row)
        row["Revision_Key"] = _canonical_rev_key(row)
        row["Event_Key"] = _canonical_event_key(row, idx)
        tx_rows.append(row)
        by_rev[row["Revision_Key"]].append(row)
        by_doc[row["Global_Document_Key"]].append(row)

    rev_rows: list[dict[str, Any]] = []
    if revisions is not None:
        for r in revisions:
            item = dict(r)
            item["Global_Document_Key"] = _canonical_doc_key(item)
            item["Revision_Key"] = _canonical_rev_key(item)
            rev_rows.append(item)
    else:
        for rkey, grp in by_rev.items():
            latest_ev = max(grp, key=lambda r: (_clean_text(r.get("Event Date", "")), _clean_text(r.get("Event_Key", ""))))
            link = next((r.get("Document Link", "") for r in reversed(grp) if r.get("Document Link")), "")
            orig_link = next((r.get("Original_Hyperlink_Target", "") for r in reversed(grp) if r.get("Original_Hyperlink_Target")), "")
            rev_rows.append({
                "Project No.": latest_ev.get("Project No.", ""),
                "Source Family": latest_ev.get("Source Family", ""),
                "Document No.": latest_ev.get("Document No.", ""),
                "Document Title": latest_ev.get("Document Title", ""),
                "Revision": latest_ev.get("Revision", ""),
                "Revision Event Count": len(grp),
                "Original Worksheet": latest_ev.get("Original Worksheet", ""),
                "Original Section": latest_ev.get("Original Section", ""),
                "Latest Event Date": latest_ev.get("Event Date", ""),
                "Latest Event Status": latest_ev.get("Event Status", ""),
                "Document Link": link,
                "Source File": latest_ev.get("Source File", ""),
                "Source Sheet": latest_ev.get("Source Sheet", ""),
                "Source Row": latest_ev.get("Source Row", ""),
                "Source Cell": latest_ev.get("Source Cell", ""),
                "Original_Hyperlink_Target": orig_link,
                "Source Workbook Path": latest_ev.get("Source Workbook Path", ""),
                "Global_Document_Key": latest_ev["Global_Document_Key"],
                "Revision_Key": rkey,
            })

    revs_by_doc: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in rev_rows:
        revs_by_doc[r["Global_Document_Key"]].append(r)

    ambiguity_flags: list[dict[str, Any]] = []
    doc_rows: list[dict[str, Any]] = []
    if documents is not None:
        for d in documents:
            item = dict(d)
            item["Global_Document_Key"] = _canonical_doc_key(item)
            doc_rows.append(item)
    else:
        for dkey, doc_events in by_doc.items():
            doc_revs = revs_by_doc.get(dkey, [])
            chosen_rev, flags = resolve_latest_revision(doc_revs)
            ambiguity_flags.extend(flags)
            base_ev = doc_events[-1]
            if chosen_rev is not None:
                matching = [e for e in doc_events if e["Revision_Key"] == chosen_rev["Revision_Key"]]
                if matching:
                    base_ev = matching[-1]
            entry: dict[str, Any] = {
                "Project No.": base_ev.get("Project No.", ""),
                "Source Family": base_ev.get("Source Family", ""),
                "Discipline": base_ev.get("Discipline", ""),
                "Category": base_ev.get("Category", ""),
                "Subcategory": base_ev.get("Subcategory", ""),
                "Document No.": base_ev.get("Document No.", ""),
                "Document Title": base_ev.get("Document Title", ""),
                "Company Document No.": base_ev.get("Company Document No.", ""),
                "Latest Revision": chosen_rev.get("Revision", "") if chosen_rev else base_ev.get("Revision", ""),
                "Latest Event Date": chosen_rev.get("Latest Event Date", "") if chosen_rev else base_ev.get("Event Date", ""),
                "Latest Event Status": chosen_rev.get("Latest Event Status", "") if chosen_rev else base_ev.get("Event Status", ""),
                "Original Worksheet": base_ev.get("Original Worksheet", ""),
                "Original Section": base_ev.get("Original Section", ""),
                "Revision Count": len(doc_revs),
                "Event Count": len(doc_events),
                "Document Link": (chosen_rev.get("Document Link", "") if chosen_rev else "") or base_ev.get("Document Link", ""),
                "Source File": base_ev.get("Source File", ""),
                "Source Sheet": base_ev.get("Source Sheet", ""),
                "Source Row": base_ev.get("Source Row", ""),
                "Source Cell": base_ev.get("Source Cell", ""),
                "Original_Hyperlink_Target": base_ev.get("Original_Hyperlink_Target", ""),
                "Source Workbook Path": base_ev.get("Source Workbook Path", ""),
                "Global_Document_Key": dkey,
            }
            for f in dyn:
                if f not in entry:
                    entry[f] = base_ev.get(f, "")
            doc_rows.append(entry)

    index_fields = list(INDEX_BASE_FIELDS) + [f for f in dyn if f not in INDEX_BASE_FIELDS]
    revision_fields = list(REVISION_BASE_FIELDS)
    transaction_fields = list(TRANSACTION_BASE_FIELDS)
    # Retain explicitly extracted submission/response/transmittal columns if
    # a source adapter exposes them outside the canonical Event Reference/Values.
    business_extras = sorted({str(k) for row in tx_rows for k in row
                             if re.search(r"transmittal|submission|response|remark", str(k), re.I)})
    transaction_fields.extend(f for f in business_extras if f not in transaction_fields)
    return {
        "index_rows": doc_rows,
        "revision_rows": rev_rows,
        "transaction_rows": tx_rows,
        "index_fields": index_fields,
        "revision_fields": revision_fields,
        "transaction_fields": transaction_fields,
        "ambiguity_flags": ambiguity_flags,
    }


def _count_links(rows: list[dict[str, Any]], fields: list[str], target_fn: Callable[[Any], str | None]) -> int:
    active_cols = [f for f in LINK_FIELDS if f in fields]
    if not active_cols:
        return 0
    total = 0
    for row in rows:
        for col in active_cols:
            if target_fn(row.get(col)) is not None:
                total += 1
    return total


def capacity_preflight(
    datasets: dict[str, Any],
    *,
    target_fn: Callable[[Any], str | None],
    row_limit: int = MAX_EXCEL_ROWS,
    col_limit: int = MAX_EXCEL_COLS,
    link_limit: int = MAX_EXCEL_LINKS,
) -> dict[str, Any]:
    """Check Excel row, column, and hyperlink limits across all three mandatory sheets."""
    sheets = [
        ("INDEX", datasets["index_rows"], datasets["index_fields"]),
        ("REVISION HISTORY", datasets["revision_rows"], datasets["revision_fields"]),
        ("TRANSACTION HISTORY", datasets["transaction_rows"], datasets["transaction_fields"]),
    ]
    report: dict[str, dict[str, Any]] = {}
    exceeded_reasons: list[str] = []
    for name, rows, fields in sheets:
        links = _count_links(rows, fields, target_fn)
        row_over = len(rows) > row_limit
        col_over = len(fields) > col_limit
        link_over = links > link_limit
        report[name] = {
            "rows": len(rows),
            "row_limit": row_limit,
            "row_exceeded": row_over,
            "columns": len(fields),
            "column_limit": col_limit,
            "column_exceeded": col_over,
            "native_links": links,
            "link_limit": link_limit,
            "link_exceeded": link_over,
        }
        if col_over:
            exceeded_reasons.append(f"{name}: {len(fields)} columns exceed Excel ceiling {col_limit}")
        if row_over:
            exceeded_reasons.append(f"{name}: {len(rows)} rows exceed Excel ceiling {row_limit}")
        if link_over:
            exceeded_reasons.append(f"{name}: {links} native hyperlinks exceed Excel ceiling {link_limit}")

    requires_partition = bool(exceeded_reasons) and not any(v["column_exceeded"] for v in report.values())
    blocked = any(v["column_exceeded"] for v in report.values())
    return {
        "fits_single_workbook": not exceeded_reasons,
        "requires_partition": requires_partition,
        "requires_owner_consent": requires_partition,
        "blocked": blocked,
        "reasons": exceeded_reasons,
        "sheets": report,
        "ambiguity_flags": datasets.get("ambiguity_flags", []),
    }


def _write_table_sheet(
    book: xlsxwriter.Workbook,
    sheet_name: str,
    table_name: str,
    rows: list[dict[str, Any]],
    fields: list[str],
    *,
    target_fn: Callable[[Any], str | None],
    date_fmt: Any,
    header_fmt: Any,
) -> dict[str, int]:
    ws = book.add_worksheet(sheet_name)
    links_written = 0
    for col_idx, header in enumerate(fields):
        ws.write_string(0, col_idx, header, header_fmt)
    for row_idx, row in enumerate(rows, 1):
        for col_idx, field in enumerate(fields):
            val = row.get(field, "")
            if isinstance(val, (dict, list)):
                val = json.dumps(val, ensure_ascii=False)
            if isinstance(val, str) and len(val) > 32767:
                raise ValueError(f"Cell exceeds Excel 32,767 character limit in {sheet_name}.{field}")
            if field in DATE_FIELDS and isinstance(val, str) and len(val) == 10:
                dt = _parse_iso_date(val)
                if dt is not None:
                    serial = (dt - datetime(1899, 12, 31)).days + (1 if dt >= datetime(1900, 3, 1) else 0)
                    ws.write_number(row_idx, col_idx, serial, date_fmt)
                    continue
            target = target_fn(val) if field in LINK_FIELDS else None
            if target is not None:
                rc = ws.write_url(row_idx, col_idx, target, string=str(val))
                if rc != 0:
                    raise ValueError(f"Excel hyperlink write rejected in {sheet_name}.{field}")
                links_written += 1
                continue
            if isinstance(val, bool):
                ws.write_boolean(row_idx, col_idx, val)
            elif isinstance(val, (int, float)) and field not in ("Project No.", "Document No.", "Company Document No.", "Revision", "Latest Revision"):
                ws.write_number(row_idx, col_idx, val)
            else:
                text = _clean_text(val)
                if text:
                    ws.write_string(row_idx, col_idx, text)
    last_row = max(1, len(rows))
    rc = ws.add_table(
        0,
        0,
        last_row,
        len(fields) - 1,
        {"name": table_name, "columns": [{"header": f} for f in fields]},
    )
    if rc != 0:
        raise ValueError(f"Excel table creation failed for {table_name}")
    ws.freeze_panes(1, 0)
    ws.set_column(0, len(fields) - 1, 18)
    return {"rows": len(rows), "columns": len(fields), "native_links": links_written}


def _write_document_explorer_sheet(
    book: xlsxwriter.Workbook,
    index_rows: list[dict[str, Any]],
    index_fields: list[str],
    *,
    revision_rows: list[dict[str, Any]], revision_fields: list[str],
    transaction_rows: list[dict[str, Any]], transaction_fields: list[str],
    header_fmt: Any,
) -> None:
    ws = book.add_worksheet("DOCUMENT EXPLORER")
    ws.write_string(0, 0, "NMDC Document Explorer (Macro-Free)", header_fmt)
    ws.write_string(1, 0, "Selected Document Key")
    selector_rows,selector_fields,selector_sheet = (index_rows,index_fields,"INDEX") if index_rows else (transaction_rows,transaction_fields,"TRANSACTION HISTORY")
    default_key = selector_rows[0]["Global_Document_Key"] if selector_rows else ""
    ws.write_string(1, 1, str(default_key))
    if selector_rows:
        key_col = selector_fields.index("Global_Document_Key")
        col_letter = xlsxwriter.utility.xl_col_to_name(key_col)
        book.define_name("NMDC_DOCUMENT_KEYS",f"='{selector_sheet}'!${col_letter}$2:${col_letter}${len(selector_rows) + 1}")
        ws.data_validation("B2", {"validate":"list","source":"=NMDC_DOCUMENT_KEYS"})
    ws.write_string(3, 0, "Field", header_fmt)
    ws.write_string(3, 1, "Live Lookup Formula", header_fmt)
    ws.write_string(3, 2, "Snapshot Fallback Value", header_fmt)
    summary_fields = ["Project No.", "Document No.", "Document Title", "Latest Revision", "Latest Event Date", "Latest Event Status", "Document Link"]
    key_col_letter = xlsxwriter.utility.xl_col_to_name(index_fields.index("Global_Document_Key"))
    first_row = index_rows[0] if index_rows else {}
    for offset, field in enumerate(summary_fields, 4):
        ws.write_string(offset, 0, field)
        if field in index_fields:
            f_letter = xlsxwriter.utility.xl_col_to_name(index_fields.index(field))
            ws.write_formula(
                offset,
                1,
                f'=IFERROR(INDEX(INDEX!${f_letter}$2:${f_letter}${max(2, len(index_rows) + 1)},MATCH($B$2,INDEX!${key_col_letter}$2:${key_col_letter}${max(2, len(index_rows) + 1)},0)),"")',
                None,
                _clean_text(first_row.get(field, "")),
            )
        ws.write_string(offset, 2, _clean_text(first_row.get(field, "")))
    # Separate horizontal spill areas avoid collisions between variable history
    # lengths. Source tables remain the authoritative hyperlink/date views.
    ws.write_string(13,0,"Microsoft 365: choose a document key in B2 to filter both histories below.")
    ws.write_url(14, 0, "internal:'REVISION HISTORY'!A1", string="Open revision history")
    ws.write_url(15, 0, "internal:'TRANSACTION HISTORY'!A1", string="Open transaction history")
    ws.write_string(16,0,"Fallback: filter the Global_Document_Key column in the linked native tables. Links and date formats remain there.")
    def filtered_history(title,rows,fields,start_col):
        start_row=19
        ws.write_string(start_row-2,start_col,title,header_fmt)
        for i,field in enumerate(fields):ws.write_string(start_row-1,start_col+i,field,header_fmt)
        if not rows:
            ws.write_string(start_row,start_col,"No history in this workbook part");return
        last=xlsxwriter.utility.xl_col_to_name(len(fields)-1)
        key=xlsxwriter.utility.xl_col_to_name(fields.index("Global_Document_Key"))
        rng=f"'{title}'!$A$2:${last}${len(rows)+1}"
        keys=f"'{title}'!${key}$2:${key}${len(rows)+1}"
        formula=f'=IF(COUNTIF({keys},$B$2)>{MAX_EXCEL_ROWS-start_row},"Use native table filter for this large history",FILTER(IF({rng}="","",{rng}),{keys}=$B$2,"No matching history"))'
        ws.write_dynamic_array_formula(start_row,start_col,start_row,start_col,formula,None,"Recalculate in Microsoft 365; native table fallback above.")
        ws.set_column(start_col,start_col+len(fields)-1,18)
    if len(revision_fields)+len(transaction_fields)+2<=MAX_EXCEL_COLS:
        filtered_history("REVISION HISTORY",revision_rows,revision_fields,0)
        filtered_history("TRANSACTION HISTORY",transaction_rows,transaction_fields,len(revision_fields)+2)
    else:
        ws.write_string(18,0,"Combined history exceeds worksheet width; use the native table links above.")
    ws.freeze_panes(4, 0)
    ws.set_column(0, 2, 28)


def build_multisheet_workbook(
    datasets: dict[str, Any],
    *,
    target_fn: Callable[[Any], str | None],
    include_explorer: bool = False,
    row_limit: int = MAX_EXCEL_ROWS,
    col_limit: int = MAX_EXCEL_COLS,
    link_limit: int = MAX_EXCEL_LINKS,
) -> bytes:
    """Build a macro-free 3-sheet (or 4-sheet with DOCUMENT EXPLORER) Excel workbook."""
    check = capacity_preflight(
        datasets,
        target_fn=target_fn,
        row_limit=row_limit,
        col_limit=col_limit,
        link_limit=link_limit,
    )
    if not check["fits_single_workbook"]:
        raise ValueError("Excel capacity limits exceeded. Preview and explicitly confirm partitioned export: " + "; ".join(check["reasons"]))

    out = io.BytesIO()
    with xlsxwriter.Workbook(
        out,
        {"in_memory": True, "strings_to_formulas": False, "strings_to_urls": False},
    ) as book:
        date_fmt = book.add_format({"num_format": "dd/mm/yyyy"})
        header_fmt = book.add_format({"bold": True})
        _write_table_sheet(
            book,
            "INDEX",
            "NMDC_INDEX",
            datasets["index_rows"],
            datasets["index_fields"],
            target_fn=target_fn,
            date_fmt=date_fmt,
            header_fmt=header_fmt,
        )
        _write_table_sheet(
            book,
            "REVISION HISTORY",
            "NMDC_REVISION_HISTORY",
            datasets["revision_rows"],
            datasets["revision_fields"],
            target_fn=target_fn,
            date_fmt=date_fmt,
            header_fmt=header_fmt,
        )
        _write_table_sheet(
            book,
            "TRANSACTION HISTORY",
            "NMDC_TRANSACTION_HISTORY",
            datasets["transaction_rows"],
            datasets["transaction_fields"],
            target_fn=target_fn,
            date_fmt=date_fmt,
            header_fmt=header_fmt,
        )
        if include_explorer:
            _write_document_explorer_sheet(
                book,
                datasets["index_rows"],
                datasets["index_fields"],
                revision_rows=datasets["revision_rows"],revision_fields=datasets["revision_fields"],
                transaction_rows=datasets["transaction_rows"],transaction_fields=datasets["transaction_fields"],
                header_fmt=header_fmt,
            )
    return out.getvalue()


def _subset_datasets(datasets: dict[str, Any], doc_keys: set[str], tx_slice: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    tx = tx_slice if tx_slice is not None else [r for r in datasets["transaction_rows"] if r["Global_Document_Key"] in doc_keys]
    rev_keys = {r["Revision_Key"] for r in tx}
    revs = [r for r in datasets["revision_rows"] if r["Global_Document_Key"] in doc_keys and (tx_slice is None or r["Revision_Key"] in rev_keys)]
    docs = [r for r in datasets["index_rows"] if r["Global_Document_Key"] in doc_keys]
    return {
        "index_rows": docs,
        "revision_rows": revs,
        "transaction_rows": tx,
        "index_fields": datasets["index_fields"],
        "revision_fields": datasets["revision_fields"],
        "transaction_fields": datasets["transaction_fields"],
        "ambiguity_flags": datasets.get("ambiguity_flags", []),
    }


def _build_master_directory_xlsx(directory_rows: list[dict[str, Any]]) -> bytes:
    fields = [
        "Part File",
        "Project Scope",
        "Source Families",
        "Split History Flag",
        "INDEX Rows",
        "REVISION HISTORY Rows",
        "TRANSACTION HISTORY Rows",
        "SHA-256",
    ]
    out = io.BytesIO()
    with xlsxwriter.Workbook(out, {"in_memory": True, "strings_to_formulas": False, "strings_to_urls": False}) as book:
        ws = book.add_worksheet("MASTER DIRECTORY")
        hdr = book.add_format({"bold": True})
        for col_idx, name in enumerate(fields):
            ws.write_string(0, col_idx, name, hdr)
        for row_idx, row in enumerate(directory_rows, 1):
            for col_idx, name in enumerate(fields):
                val = row.get(name, "")
                if name == "Part File":
                    rc = ws.write_url(row_idx, col_idx, "external:" + str(val) + "#INDEX!A1", string=str(val))
                    if rc != 0:
                        raise ValueError("Master directory link capacity exceeded.")
                elif isinstance(val, int):
                    ws.write_number(row_idx, col_idx, val)
                else:
                    ws.write_string(row_idx, col_idx, _clean_text(val))
        ws.add_table(0, 0, max(1, len(directory_rows)), len(fields) - 1, {"name": "NMDC_MASTER_DIRECTORY", "columns": [{"header": f} for f in fields]})
        ws.freeze_panes(1, 0)
        ws.set_column(0, len(fields) - 1, 22)
    return out.getvalue()


def partition_multisheet_export(
    datasets: dict[str, Any],
    *,
    target_fn: Callable[[Any], str | None],
    snapshot_id: str = "",
    include_explorer: bool = False,
    owner_confirmed: bool = False,
    row_limit: int = MAX_EXCEL_ROWS,
    col_limit: int = MAX_EXCEL_COLS,
    link_limit: int = MAX_EXCEL_LINKS,
) -> bytes:
    """Partition a large multi-sheet export by Project No./Source Family with Master Directory and manifest."""
    if not owner_confirmed:
        raise ValueError("Explicit owner consent is required before generating a partitioned multi-workbook export.")
    preflight = capacity_preflight(
        datasets,
        target_fn=target_fn,
        row_limit=row_limit,
        col_limit=col_limit,
        link_limit=link_limit,
    )
    if preflight["blocked"]:
        raise ValueError("Column count exceeds Excel ceiling; reduce columns before exporting.")
    if preflight["fits_single_workbook"]:
        raise ValueError("Partitioning is not required; dataset fits in a single multi-sheet workbook.")

    # Group documents by (Project No., Source Family) to keep complete document histories together.
    groups: dict[tuple[str, str], list[str]] = defaultdict(list)
    for d in datasets["index_rows"]:
        groups[(str(d.get("Project No.", "")), str(d.get("Source Family", "")))].append(d["Global_Document_Key"])

    partitions: list[tuple[str, set[str], list[dict[str, Any]] | None, bool]] = []
    cur_keys: set[str] = set()
    cur_projects: list[str] = []

    def _fits(keys: set[str], tx_override: list[dict[str, Any]] | None = None) -> bool:
        sub = _subset_datasets(datasets, keys, tx_slice=tx_override)
        return capacity_preflight(sub, target_fn=target_fn, row_limit=row_limit, col_limit=col_limit, link_limit=link_limit)["fits_single_workbook"]

    for (proj, fam), keys in sorted(groups.items()):
        candidate = cur_keys | set(keys)
        if cur_keys and _fits(candidate):
            cur_keys = candidate
            cur_projects.append(f"{proj}/{fam}".strip("/"))
            continue
        if cur_keys:
            partitions.append((", ".join(sorted(set(cur_projects))), set(cur_keys), None, False))
            cur_keys = set()
            cur_projects = []
        if _fits(set(keys)):
            cur_keys = set(keys)
            cur_projects = [f"{proj}/{fam}".strip("/")]
            continue
        # Group alone exceeds ceiling: pack document-by-document, splitting giant individual document histories explicitly.
        doc_bucket: set[str] = set()
        for dk in keys:
            if doc_bucket and _fits(doc_bucket | {dk}):
                doc_bucket.add(dk)
                continue
            if doc_bucket:
                partitions.append((f"{proj}/{fam}".strip("/"), set(doc_bucket), None, False))
                doc_bucket = set()
            if _fits({dk}):
                doc_bucket = {dk}
            else:
                # Single giant document history: split TRANSACTION HISTORY in deterministic chunks.
                doc_tx = [r for r in datasets["transaction_rows"] if r["Global_Document_Key"] == dk]
                start = 0
                while start < len(doc_tx):
                    end = min(len(doc_tx), start + max(1, row_limit))
                    while end > start + 1 and not _fits({dk}, tx_override=doc_tx[start:end]):
                        end = start + max(1, (end - start) // 2)
                    partitions.append((f"{proj}/{fam}".strip("/"), {dk}, doc_tx[start:end], True))
                    start = end
        if doc_bucket:
            partitions.append((f"{proj}/{fam}".strip("/"), set(doc_bucket), None, False))

    if cur_keys:
        partitions.append((", ".join(sorted(set(cur_projects))), set(cur_keys), None, False))

    buf = io.BytesIO()
    manifest_parts = []
    directory_rows = []
    seen = {kind: set() for kind in ("index_rows", "revision_rows", "transaction_rows")}
    keys_for = {"index_rows": "Global_Document_Key", "revision_rows": "Revision_Key", "transaction_rows": "Event_Key"}
    expected = {}
    for kind, key in keys_for.items():
        ids = [str(row[key]) for row in datasets[kind]]
        if len(set(ids)) != len(ids):
            raise ValueError(f"Duplicate canonical identity in {kind}; correct before partitioning.")
        expected[kind] = set(ids)
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        for idx, (scope_label, keys, tx_override, split_flag) in enumerate(partitions, 1):
            sub = _subset_datasets(datasets, keys, tx_slice=tx_override)
            # Giant-document splits may overlap document/revision parents.
            # Publish each parent once; manifest routes all transaction parts.
            for kind, key in keys_for.items():
                unique = []
                for row in sub[kind]:
                    identity = str(row[key])
                    if identity in seen[kind]:
                        if kind == "transaction_rows" or not split_flag:
                            raise ValueError(f"Partition duplicates a canonical identity in {kind}.")
                        continue
                    seen[kind].add(identity)
                    unique.append(row)
                sub[kind] = unique
            wb_bytes = build_multisheet_workbook(
                sub,
                target_fn=target_fn,
                include_explorer=include_explorer,
                row_limit=row_limit,
                col_limit=col_limit,
                link_limit=link_limit,
            )
            filename = f"NMDC_INDEX_PART_{idx:03d}.xlsx"
            zf.writestr(filename, wb_bytes)
            sha = hashlib.sha256(wb_bytes).hexdigest()
            fams = sorted({str(r.get("Source Family", "")) for r in sub["index_rows"] if r.get("Source Family")})
            manifest_parts.append({
                "file": filename,
                "project_scope": scope_label,
                "source_families": fams,
                "split_single_document_history": split_flag,
                "index_rows": len(sub["index_rows"]),
                "revision_rows": len(sub["revision_rows"]),
                "transaction_rows": len(sub["transaction_rows"]),
                "document_keys": sorted(keys),
                "bytes": len(wb_bytes),
                "sha256": sha,
            })
            directory_rows.append({
                "Part File": filename,
                "Project Scope": scope_label,
                "Source Families": ", ".join(fams),
                "Split History Flag": "YES (split giant document history)" if split_flag else "NO (complete document histories)",
                "INDEX Rows": len(sub["index_rows"]),
                "REVISION HISTORY Rows": len(sub["revision_rows"]),
                "TRANSACTION HISTORY Rows": len(sub["transaction_rows"]),
                "SHA-256": sha,
            })

        if seen != expected:
            raise ValueError("Partition reconciliation failed; no incomplete archive was delivered.")
        master_dir_bytes = _build_master_directory_xlsx(directory_rows)
        zf.writestr("NMDC_MASTER_DIRECTORY.xlsx", master_dir_bytes)
        manifest = {
            "schema": "nmdc-multisheet-partition-v1",
            "snapshot_id": snapshot_id,
            "total_index_rows": len(datasets["index_rows"]),
            "total_revision_rows": len(datasets["revision_rows"]),
            "total_transaction_rows": len(datasets["transaction_rows"]),
            "master_directory": {
                "file": "NMDC_MASTER_DIRECTORY.xlsx",
                "sha256": hashlib.sha256(master_dir_bytes).hexdigest(),
            },
            "parts": manifest_parts,
        }
        zf.writestr("manifest.json", json.dumps(manifest, indent=2, ensure_ascii=False))
    return buf.getvalue()
