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

AUDIT_VERSION="mapped-coverage-v4"


def _stable(value):
    return json.dumps(value,ensure_ascii=False,sort_keys=True,separators=(",",":"),default=str)


def _identity(value):
    return str(value or "").strip()


def _serial_column(model,layout,col):
    identity={c for c in (layout.document_col,layout.company_document_col,layout.title_col,layout.revision_col) if c}
    if not identity or col>=min(identity):
        return False
    path=extractor._header_path(model,col,layout.header_start,layout.header_end)
    # Some multi-section sheets append a single section letter to the header.
    if len(path)==2 and re.fullmatch(r"[A-Z][.]?",path[-1].strip()):
        path=path[:1]
    if not path:
        return False
    label=path[-1]
    return label.strip()=="#" or extractor.norm_text(label) in {"sr no","serial no","serial number","s no","sl no","s/n","item no","item number","sequence no"}


def _empty_except(model,row,allowed):
    return not any(model.hyperlink(row,c) or (c not in allowed and
                   (str(model.value(row,c)).strip() or (row,c) in model.formulas))
                   for c in range(1,model.max_col+1))


def _serial_only_placeholder(model,layout,row,values):
    """Allow verified serial increments only, never an arbitrary numeric formula."""
    if len(values)!=1:
        return False
    col,value=next(iter(values.items()))
    if not re.fullmatch(r"[1-9][0-9]*(?:[.]0+)?",value) or not _serial_column(model,layout,col):
        return False
    if not _empty_except(model,row,{col}):
        return False
    if (row,col) in model.formulas:
        # Verify the cached increment against its actual predecessor without
        # executing formulas. For merged rows the anchor can be several rows up.
        match=re.fullmatch(extractor._col_letter(col)+r"([1-9][0-9]{0,6})[+]1",model.formulas[row,col])
        if not match or not layout.data_start<=int(match[1])<row:
            return False
        prior=str(model.value(int(match[1]),col)).strip()
        if not re.fullmatch(r"[1-9][0-9]{0,6}",prior) or value!=str(int(prior)+1):
            return False
    return True


def _trailing_project_slots(model,layout,raw_rows):
    """A contiguous run of pre-numbered blank slots following a real project row."""
    end=max(raw_rows,default=0)
    if set(raw_rows.get(end,{}))!={1,2} or not _serial_column(model,layout,1):
        return set()
    if any(c and c<=2 for c in (layout.document_col,layout.company_document_col,layout.title_col,layout.revision_col)):
        return set()
    if extractor._header_path(model,2,layout.header_start,layout.header_end)!=("PROJECT",):
        return set()
    project=raw_rows[end][2]
    if not re.fullmatch(r"[1-9][0-9]{3}",project):
        return set()
    row=end
    while row>layout.data_start and set(raw_rows.get(row,{}))=={1,2}:
        prior=raw_rows.get(row-1,{})
        if (prior.get(2)!=project or not re.fullmatch(r"[1-9][0-9]{0,6}",prior.get(1,""))
                or raw_rows[row][1]!=str(int(prior[1])+1)
                or (row,1) in model.formulas or (row,2) in model.formulas
                or not _empty_except(model,row,{1,2})):
            return set()
        row-=1
    document=_identity(model.value(row,layout.document_col)) if layout.document_col else ""
    if not extractor._looks_identifier(document) or not re.search(r"(?<![0-9])"+project+r"(?![0-9])",document):
        return set()
    return set(range(row+1,end+1))


def _approval_legend(model,layout,raw_rows):
    """Identify complete register footers, never generic single-cell notes.

    Match only a terminal class legend and approval-code definitions in one
    serial column. Restrict terms to known definitions so appended operational
    notes, identifiers, event cells, links or formulas remain reviewable.
    """
    end=max(raw_rows,default=0)
    class_lines={
        "1 issued for approval 2 issued for review and comments 3 issued for information",
        "1 issued for approval 2 issued for review and comments 3 issued for information 4 rejected",
        "approval review information as built",
        "1 issued for comments and approval 2 issued for construction 3 issued for information",
    }
    code_lines={
        "1 accepted 2 accepted with comments 2a accepted with minor comments",
        "3 not accepted revise and resubmit 4 for information",
        "1 rejected 2 commented work may proceed 3 approved 4 for information",
        "a accepted without comments b accepted subject to comments c not accepted d information only",
        "a approved b approved with comments c revise and re submit d rejected e retained for information",
        "a approved b generally acceptable incorporate comments and re submit c not acceptable d for information",
        "1 rejected 2 comments as noted 3 no comments 4 information only",
        "1 the comment has been satisfactorily closed 2 the comment requires action 3 an observation that requires no action",
    }
    for start in (end-2,end-1):
        if start<layout.data_start or len(raw_rows.get(start,{}))!=1:
            continue
        col=next(iter(raw_rows[start]))
        if not _serial_column(model,layout,col):
            continue
        rows=range(start,end+1)
        if any(set(raw_rows.get(r,{}))!={col} or (r,col) in model.formulas or not _empty_except(model,r,{col}) for r in rows):
            continue
        lines=[extractor.norm_text(raw_rows[r][col]) for r in rows]
        if not lines[0].startswith("document class ") or lines[0][15:] not in class_lines:
            continue
        codes=[]
        for line in lines[1:]:
            match=re.fullmatch(r"[a-z]+(?: [a-z]+)?(?: approval)? code (.+)",line)
            if match and match[1] in code_lines:
                codes.append(match[1])
            elif codes and codes[-1].startswith("1 accepted 2 ") and line=="3 not accepted revise and resubmit 4 for information":
                codes.append(line)
            else:
                break
        if len(codes)==len(lines)-1:
            return set(rows)
    return set()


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
    legend_rows=_approval_legend(model,layout,raw_rows)
    project_slots=_trailing_project_slots(model,layout,raw_rows)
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
            if not values or repeat or section or placeholders or serial_only or row in legend_rows or row in project_slots:
                structural+=1
                reason=("APPROVAL_CODE_LEGEND" if row in legend_rows else "SERIAL_PROJECT_EMPTY_SLOT" if row in project_slots else
                        "SERIAL_ONLY_EMPTY_REGISTER_ROW" if serial_only else "REPEATED_HEADER" if repeat else "SECTION_MARKER" if section else "PLACEHOLDER_ONLY" if placeholders else "BLANK")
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
