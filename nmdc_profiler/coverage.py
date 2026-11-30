"""Independent mapped-cell reconciliation for a staged source contribution.

The layout is the existing validated parser layout; this audit does not claim
that an inferred layout proves every possible business interpretation. It
compares source coordinates, mapped values and event multiplicity separately
from the extraction loop, and retains unknown/unmapped source content for review.
"""
from __future__ import annotations

import hashlib
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from pathlib import Path

from . import extractor
from .parser_profiles import adapt_flat_model
from .update_engine import _read_json, _read_jsonl, _write_json_atomic

AUDIT_VERSION="mapped-coverage-v3"


def _stable(value):
    return json.dumps(value,ensure_ascii=False,sort_keys=True,separators=(",",":"),default=str)


def _identity(value):
    return str(value or "").strip()


def _serial_only_placeholder(model,layout,row,values):
    """An ordinal in an otherwise empty, explicitly labelled serial column.

    Never infer a structural row from a numeric cell alone. An effective merged
    value, formula, hyperlink, document/title/revision/event or unknown header
    makes the row unresolved.
    """
    if len(values)!=1:
        return False
    col,value=next(iter(values.items()))
    if not re.fullmatch(r"[1-9][0-9]*(?:[.]0+)?",value):
        return False
    identity={c for c in (layout.document_col,layout.company_document_col,layout.title_col,layout.revision_col) if c}
    if col in identity or not identity or col>=min(identity):
        return False
    path=extractor._header_path(model,col,layout.header_start,layout.header_end)
    if not path:
        return False
    label=path[-1]
    known=label.strip()=="#" or extractor.norm_text(label) in {"sr no","serial no","serial number","s no","sl no","s/n","item no","item number","sequence no"}
    if not known:
        return False
    if any(r==row for r,_ in model.formulas) or any(r==row for r,_ in model.hyperlinks):
        return False
    if any(c!=col and (str(model.value(row,c)).strip() or model.hyperlink(row,c)) for c in range(1,model.max_col+1)):
        return False
    return True


def audit_model(model,layout,records):
    """Report exact mapped omissions and unknown data coordinates."""
    observed=defaultdict(list)
    for record in records:
        observed[int(record["Source Row"])].append(record)
    raw_rows=defaultdict(dict)
    for (row,col),value in model.cells.items():
        if str(value).strip():raw_rows[row][col]=str(value).strip()
    identity_columns={c for c in (layout.document_col,layout.company_document_col,layout.title_col,layout.revision_col) if c}
    event_columns={c for _,group in layout.event_groups for c in group}
    mapped=identity_columns|event_columns|set(layout.metadata_cols)
    header_paths={c:extractor._header_path(model,c,layout.header_start,layout.header_end) for c in mapped}
    issues=[]
    accounted=set()
    structural=0
    structural_evidence=[]
    expected_events=0
    candidates=0
    def issue(code,row,col,expected,actual):
        issues.append({"code":code,"row":row,"cell":extractor._col_letter(col or 1)+str(row),"expected":expected,"actual":actual})
    data_rows=sorted(set(r for r in raw_rows if r>=layout.data_start)|set(observed))
    for row in data_rows:
        values=raw_rows.get(row,{})
        get=lambda c:_identity(model.value(row,c)) if c else ""
        document,company,title,revision=(get(layout.document_col),get(layout.company_document_col),get(layout.title_col),get(layout.revision_col))
        if not document and extractor._looks_identifier(company):document=company
        if not (extractor._looks_identifier(document) or extractor._looks_identifier(company)):
            labels={v.casefold() for v in values.values()}
            repeat=extractor._is_doc_header(document) and (not title or extractor._is_title_header(title))
            section=len(values)==1 and labels<={"documents","document","drawings","drawing"}
            placeholders=bool(values) and labels<={"-","--","n/a","na","nil","none","tbd","to be advised","to be confirmed"}
            serial_only=_serial_only_placeholder(model,layout,row,values)
            if not values or repeat or section or placeholders or serial_only:
                structural+=1
                reason=("SERIAL_ONLY_EMPTY_REGISTER_ROW" if serial_only else "REPEATED_HEADER" if repeat else "SECTION_MARKER" if section else "PLACEHOLDER_ONLY" if placeholders else "BLANK")
                structural_evidence.append({"row":row,"cell":extractor._col_letter(min(values)) + str(row) if values else "","reason":reason})
            else:
                issue("COVERAGE_UNKNOWN_ROW",row,min(values),"Recognized data or explicit structural/exclusion reason","Unmapped nonempty source row")
            if observed.get(row):
                issue("COVERAGE_UNEXPECTED_RECORD",row,layout.document_col,"No extracted event for structural/unknown row",str(len(observed[row]))+" events")
            continue
        candidates+=1
        accounted.add(row)
        actual=observed.get(row,[])
        for name,value,col in (("Document No.",document,layout.document_col),("Company Document No.",company,layout.company_document_col),("Document Title",title,layout.title_col),("Revision",revision,layout.revision_col)):
            if col and (not actual or any(_identity(r.get(name))!=value for r in actual)):
                issue("COVERAGE_IDENTITY_VALUE",row,col,name+" matches source value","Missing or different extracted value")
        expected=[]
        for event_type,cols in layout.event_groups:
            event={};dates=[];refs=[];statuses=[]
            for col in cols:
                raw=get(col)
                if not raw:continue
                label=extractor._event_value_label(header_paths[col],col)
                key=label if label not in event else label+"@"+extractor._col_letter(col)
                kind=extractor._event_field_kind(label)
                normalized_label=extractor.norm_text(label)
                if kind=="date":
                    raw,warning=extractor._normalize_date(raw)
                    if raw and not warning and re.fullmatch(r"\d{4}-\d{2}-\d{2}",raw):
                        rank=40 if "actual" in normalized_label else 30 if any(x in normalized_label for x in ("response","approval")) else 10 if "planned" in normalized_label else 20
                        dates.append((rank,col,raw))
                if kind=="reference" or re.fullmatch(r"(?:outgoing )?(?:ref|reference)(?: no)?",normalized_label):refs.append(raw)
                if kind=="status":statuses.append(raw)
                event[key]=raw
            if event:expected.append((event_type,_stable(event),max(dates,default=(0,0,""))[2],"; ".join(refs),"; ".join(statuses)))
        if not expected:expected=[("RECORD","{}","","","")]
        expected_events+=len(expected)
        actual_events=[]
        for record in actual:
            try:values_json=json.loads(record.get("Event Values JSON") or "{}")
            except (TypeError,ValueError):values_json={"invalid":True}
            actual_events.append((record.get("Event Type",""),_stable(values_json),_identity(record.get("Event Date")),_identity(record.get("Event Reference")),_identity(record.get("Event Status"))))
        if Counter(actual_events)!=Counter(expected):
            issue("COVERAGE_EVENT_MISMATCH",row,min(event_columns or {layout.document_col or 1}),str(len(expected))+" mapped source event group(s), all values preserved",str(len(actual_events))+" extracted event(s); count or values differ")
        expected_meta={}
        for col in layout.metadata_cols:
            value=get(col)
            if not value:continue
            label=" > ".join(header_paths[col]) if header_paths[col] else extractor._col_letter(col)
            if label in expected_meta:label+="@"+extractor._col_letter(col)
            expected_meta[label]=value
        if expected_meta and any(json.loads(r.get("Row Metadata JSON") or "{}")!=expected_meta for r in actual):
            issue("COVERAGE_METADATA_MISMATCH",row,min(layout.metadata_cols),"All mapped row metadata preserved","Missing or different extracted metadata")
        for col in sorted(set(values)-mapped):
            issue("COVERAGE_UNMAPPED_CELL",row,col,"Mapped event, metadata or explicit exclusion","Nonempty cell outside inferred layout")
    for row in sorted(set(observed)-accounted):
        if row not in data_rows:
            issue("COVERAGE_UNEXPECTED_RECORD",row,layout.document_col,"Source coordinate in selected register","Unexpected extracted record")
    return {"status":"MAPPED_VALUES_RECONCILED" if not issues else "REVIEW_REQUIRED",
            "header_start":layout.header_start,"header_end":layout.header_end,"data_start":layout.data_start,
            "non_empty_rows":len(raw_rows),"structural_rows":sum(r<layout.data_start for r in raw_rows)+structural,
            "structural_evidence":structural_evidence,
            "candidate_rows":candidates,"extracted_rows":len(observed),"expected_events":expected_events,
            "extracted_events":len(records),"unaccounted_rows":len({i["row"] for i in issues}),
            "issues":issues}


def _audit_sheet(root,item,records):
    from .full_extractor import resolve_sheet_name
    from .layout_compat import _safe_empty_register
    from . import full_extractor
    try:
        actual=resolve_sheet_name(root/item.source_file,item.worksheet)
        model=extractor.read_sheet_model(root/item.source_file,root,actual)
        if item.parser_profile is not None:model,layout=adapt_flat_model(model,item.parser_profile)
        else:
            layout,warnings=extractor.discover_layout(model)
            if layout is None:
                review={"Source File":item.source_file,"Worksheet":actual,"Warnings":warnings}
                if not records and _safe_empty_register(root,review,extractor,full_extractor):
                    return {"status":"EMPTY_REGISTER_IDENTITY_VERIFIED","non_empty_rows":len({r for r,c in model.cells}),"extracted_rows":0,"extracted_events":0,"unaccounted_rows":0,"issues":[]}
                return {"status":"UNKNOWN","extracted_rows":len({r.get("Source Row") for r in records}),"extracted_events":len(records),"unaccounted_rows":None,"issues":[{"code":"COVERAGE_LAYOUT_UNKNOWN","row":"","cell":"","expected":"Recognized safe layout","actual":"; ".join(warnings)}]}
        return audit_model(model,layout,records)
    except (OSError,ValueError,TypeError,KeyError,IndexError,zipfile.BadZipFile,ET.ParseError) as exc:
        return {"status":"UNKNOWN","extracted_rows":len({r.get("Source Row") for r in records}),"extracted_events":len(records),"unaccounted_rows":None,"issues":[{"code":"COVERAGE_AUDIT_FAILED","row":"","cell":"","expected":"Readable source and complete mapped reconciliation","actual":type(exc).__name__+": "+str(exc)}]}


def stage_coverage(catalog,stage_dir,manifest,scope,prior=None,checkpoint=None):
    """Persist run-bound evidence; reuse prior exact-input evidence only."""
    records=_read_jsonl(stage_dir/"records.jsonl")
    by_source=defaultdict(list)
    for r in records:by_source[str(r.get("Source File",""))].append(r)
    old={w["source_file"]:w for w in (prior or {}).get("workbooks",[])}
    files={f["relative_path"]:f for f in manifest["files"]}
    workbooks=[]
    flags=[]
    for i,source in enumerate(sorted(scope,key=str.casefold)):
        if checkpoint is not None:checkpoint("Reconcile extraction coverage",i,len(scope))
        entry=scope[source]
        selected=entry["selection_status"]=="SELECTED"
        rows=by_source.get(source,[])
        digest=hashlib.sha256(_stable({"version":AUDIT_VERSION,"source":files.get(source,{}).get("sha256"),"config":manifest.get("config_fingerprint"),"parser":manifest.get("parser_version"),"scope":entry,"records":rows}).encode()).hexdigest()
        previous=old.get(source)
        if previous and previous.get("identity")==digest and previous.get("coverage_status")!="UNKNOWN":
            workbooks.append(previous)
            flags.extend(previous.get("stage_flags",[]))
            continue
        result={"source_file":source,"identity":digest,"selection_status":entry["selection_status"],"selection_reason":entry["selection_reason"],"worksheets":[],"flags":[],"stage_flags":[],"extracted_rows":len(rows)}
        if not selected:
            result["coverage_status"]="EXCLUDED" if entry["selection_status"]!="REVIEW_REQUIRED" and entry.get("readability")=="READABLE" else "UNKNOWN"
            result["unaccounted_rows"]=None if result["coverage_status"]=="UNKNOWN" else 0
            workbooks.append(result);continue
        from .full_extractor import resolve_sheet_name
        items={}
        for item in catalog.work_items.get(source,[]):
            try:actual_name=resolve_sheet_name(catalog.data_dir/source,item.worksheet)
            except (KeyError,OSError,zipfile.BadZipFile,ET.ParseError):continue
            items[actual_name]=item
        sheet_records=defaultdict(list)
        for r in rows:sheet_records[str(r.get("Source Sheet",""))].append(r)
        for sheet in entry["sheets"]:
            name=sheet["name"];item=items.get(name)
            if item is not None:
                report=_audit_sheet(catalog.data_dir,item,sheet_records.pop(name,[]))
            elif sheet["action"]=="EXCLUDE":
                report={"status":"EXCLUDED","exclusion_reason":sheet["reason"],"extracted_rows":0,"extracted_events":0,"unaccounted_rows":0,"issues":[]}
            else:
                report={"status":"UNKNOWN","extracted_rows":0,"extracted_events":0,"unaccounted_rows":None,
                        "issues":[{"code":"COVERAGE_SHEET_UNACCOUNTED","row":"","cell":"","expected":"Selected extraction or explicit exclusion","actual":"No approved worksheet extraction route"}]}
            report["worksheet"]=name
            result["worksheets"].append(report)
            groups=defaultdict(list)
            for issue in report["issues"]:groups[issue["code"]].append(issue)
            for code,issues in sorted(groups.items()):
                first=issues[0];message=f"{len(issues)} coverage issue(s) in {name}: {first['actual']}. See staged coverage register for exact locations."
                flag={"level":"REVIEW","code":code,"source":source,"source_sheet":name,
                      "source_row":str(first["row"]),"source_cell":first["cell"],"message":message,
                      "recommended_action":"Correct extraction or explicitly defer the affected workbook; do not silently omit source data.",
                      "expected":first["expected"],"actual":first["actual"],"affected_count":len(issues)}
                result["stage_flags"].append(flag)
                result["flags"].append({"Flag Level":"REVIEW","Flag Code":code,"Source File":source,"Worksheet Name":name,
                    "Source Row":str(first["row"]),"Source Cell":first["cell"],"Plain-English Problem":message,"Affected Count":len(issues)})
        if sheet_records:
            flag={"level":"REVIEW","code":"COVERAGE_UNROUTED_OUTPUT","source":source,"message":"Extracted records refer to unaccounted worksheet identities.","recommended_action":"Reconcile source worksheet identities."}
            result["stage_flags"].append(flag);result["flags"].append({"Flag Level":"REVIEW","Flag Code":flag["code"],"Source File":source,"Plain-English Problem":flag["message"]})
        statuses={x["status"] for x in result["worksheets"]}
        result["coverage_status"]="UNKNOWN" if "UNKNOWN" in statuses or not statuses else ("PARTIAL" if result["stage_flags"] else "MAPPED_VALUES_RECONCILED")
        result["unaccounted_rows"]=None if "UNKNOWN" in statuses else sum(x.get("unaccounted_rows") or 0 for x in result["worksheets"])
        workbooks.append(result);flags.extend(result["stage_flags"])
    return {"audit_version":AUDIT_VERSION,"run_id":manifest["run_id"],"workbooks":workbooks,"total":len(workbooks),"issues":sum(len(w["flags"]) for w in workbooks),"scope_note":"Mapped-cell reconciliation against inferred or explicitly configured layout; not proof of unknown business semantics."},flags
