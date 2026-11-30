"""Read-only diagnostic of the corpus already present in the repository. No raw records in output."""
import hashlib, json, os, tempfile, time, statistics
from pathlib import Path
from nmdc_profiler.runtime_engine import stage_runtime_update
from nmdc_profiler.source_access import install_resilient_source_access
from nmdc_profiler.layout_compat import install_layout_compatibility
from nmdc_profiler.excel_bridge import load_latest_stage, build_event_rows
from nmdc_profiler.file_review import affected_files, save_file_review
from nmdc_profiler.update_engine import approve_stage
from v2.launcher import App, ordered_fields, export_bytes, filter_rows, partition_plan, partition_export, link_summary
import csv, io, zipfile

def hashes(root):
    return {str(p.relative_to(root)):hashlib.sha256(p.read_bytes()).hexdigest()
            for p in root.rglob("*") if p.is_file() and p.suffix.lower() in (".xlsx",".xlsm",".xls") and not p.name.startswith("~$")}
def measure(f):
    t=time.perf_counter();r=f();return r,round(time.perf_counter()-t,3)
def investigate_coverage(root,evidence):
    """Read the actual flagged coordinates; no cell text or document identifiers in diagnostic output.

    Shape and header-role evidence can guide a parser correction, but do not
    authorize exclusion or relabel an unresolved row as structural.
    """
    from collections import Counter,defaultdict
    from nmdc_profiler import extractor
    from nmdc_profiler.core import col_number,norm_text
    import re
    def role(value):
        v=str(value).strip()
        if extractor._is_doc_header(v):return "DOCUMENT_HEADER"
        if extractor._is_company_doc_header(v):return "COMPANY_DOCUMENT_HEADER"
        if extractor._is_title_header(v):return "TITLE_HEADER"
        if extractor._is_revision_header(v):return "REVISION_HEADER"
        if norm_text(v) in {"date","ref","reference","status","remarks","submission","response","transmittal","no","no.","s no"}:return "OTHER_HEADER"
        if v.casefold() in {"-","--","n/a","na","nil","none","tbd","to be advised","to be confirmed"}:return "PLACEHOLDER"
        if re.fullmatch(r"\\d{4}[-/]\\d{1,2}[-/]\\d{1,2}",v):return "DATE_SHAPE"
        if re.fullmatch(r"[+-]?\\d+(?:\\.\\d+)?",v):return "NUMERIC_SHAPE"
        if extractor._looks_identifier(v):return "IDENTIFIER_CANDIDATE"
        return "TEXT"
    groups=[]
    for workbook in evidence["workbooks"]:
        source=workbook["source_file"]
        for sheet in workbook["worksheets"]:
            issues=sheet.get("issues",[])
            if not issues:continue
            name=sheet["worksheet"];model=None;layout=None
            try:
                model=extractor.read_sheet_model(root/source,root,name)
                layout,_=extractor.discover_layout(model)
            except (OSError,ValueError,KeyError,IndexError,zipfile.BadZipFile):pass
            cells_by_row=defaultdict(dict)
            if model:
                for (row,col),value in model.cells.items():
                    if str(value).strip():cells_by_row[row][col]=value
            grouped=defaultdict(list)
            for issue in issues:grouped[issue["code"]].append(issue)
            for code,items in sorted(grouped.items()):
                shape_counts=Counter();observations=[]
                for row in sorted({i["row"] for i in items if isinstance(i.get("row"),int)}):
                    cells=cells_by_row[row]
                    positions={extractor._col_letter(col):role(value) for col,value in sorted(cells.items())}
                    labels=Counter(positions.values())
                    ident_cols={layout.document_col,layout.company_document_col}-{None} if layout else set()
                    id_candidates=[extractor._col_letter(col) for col,value in sorted(cells.items()) if role(value)=="IDENTIFIER_CANDIDATE" and col not in ident_cols]
                    same_header=[]
                    if model and layout:
                        for col,value in sorted(cells.items()):
                            if any(norm_text(value)==norm_text(model.value(header,col)) for header in range(layout.header_start,layout.header_end+1) if model.value(header,col)):
                                same_header.append(extractor._col_letter(col))
                    merged=[extractor._col_letter(col) for col in sorted(cells) if model and any(r==row and c!=col and anchor==(row,col) for (r,c),anchor in model.merge_anchor.items())]
                    shape={"roles":dict(labels),"identifier_candidates_outside_identity":id_candidates,"matches_header_columns":same_header,"horizontal_merge_anchors":merged,
                           "formula_cells":sum((row,c) in model.formulas for c in cells) if model else 0,
                           "hyperlink_cells":sum(bool(model.hyperlink(row,c)) for c in cells) if model else 0}
                    key=json.dumps(shape,sort_keys=True);shape_counts[key]+=1
                    observations.append({"row":row,"nonempty_columns":positions,**shape})
                groups.append({"source_file":source,"worksheet":name,"code":code,"count":len(items),
                    "locations":[i.get("cell","") for i in items],
                    "layout":{"header_start":layout.header_start,"header_end":layout.header_end,"data_start":layout.data_start,
                        "identity_columns":[extractor._col_letter(c) for c in sorted({layout.document_col,layout.company_document_col,layout.title_col,layout.revision_col}-{None})]} if layout else None,
                    "row_shapes":[{"count":n,**json.loads(k)} for k,n in sorted(shape_counts.items())],"observations":observations,
                    "disposition":"REVIEW_REQUIRED — shape evidence only; no exclusions applied"})
    return {"group_count":len(groups),"groups":groups,"raw_cell_values_included":False}

def run():
    root=Path(__file__).resolve().parents[1]/"DATA"
    report={"scope":"read-only repository corpus; scratch state only; no Excel UI or two-PC comparison","status":"NOT_RUN"}
    if not root.is_dir():return dict(report,reason="DATA unavailable")
    before=hashes(root)
    if not before:return dict(report,reason="No workbook files in checkout")
    report["workbook_count"]=len(before)
    install_resilient_source_access();install_layout_compatibility()
    try:
        with tempfile.TemporaryDirectory(prefix="nmdc-v2-benchmark-") as d:
            app=App(Path(d)/"workspace")
            try:
                result,elapsed=measure(lambda:stage_runtime_update(data_dir=root,state_dir=app.state,config_dir=app.config,full_rescan=True,reuse_raw_profiles=True,audit_coverage=True))
                s=load_latest_stage(app.state);rows=s["records"]
                ids=[r.get("Event_Key") for r in rows]
                report.update({"status":"MEASURED","full_stage_seconds":elapsed,"full_stage_phases":result.get("phase_times"),"events":len(rows),
                    "historical_reference_events":40494,"matches_historical_reference":len(rows)==40494,
                    "legacy_event_view_count":len(build_event_rows(rows)),"unique_event_keys":len(set(ids)),
                    "all_keys_nonempty":all(ids),"blocking_flags":result.get("blocking_flags"),"review_flags":result.get("review_flags"),
                    "source_counts":result.get("source_counts")})
                evidence=json.loads((s["stage_dir"]/"coverage-evidence.json").read_text(encoding="utf-8"))
                from collections import Counter
                report["mapped_coverage"]={"workbook_statuses":dict(Counter(w["coverage_status"] for w in evidence["workbooks"])),"issue_count":evidence["issues"],"issue_codes":dict(Counter(issue["code"] for w in evidence["workbooks"] for sh in w["worksheets"] for issue in sh.get("issues",[]))),"scope":evidence["scope_note"]}
                report["coverage_investigation"]=investigate_coverage(root,evidence)
                report["scratch_approval_scope"]="Parser benchmark only; bypasses V2 review acceptance. Coverage findings remain unresolved."
                # Disposable benchmark state, no owner production state is read or written.
                if not result.get("blocking_flags") and rows and all(ids) and len(ids)==len(set(ids)):
                    files=affected_files(app.state,result["run_id"])
                    p=Path(d)/"choices.csv"
                    with p.open("w",encoding="utf-8",newline="") as h:
                        w=csv.DictWriter(h,fieldnames=["Source File","Accept Update?","Owner Note"]);w.writeheader()
                        for f in files:w.writerow({"Source File":f["Source File"],"Accept Update?":"TRUE","Owner Note":"Disposable benchmark only"})
                    save_file_review(app.state,result["run_id"],p)
                    _,approval_time=measure(lambda:approve_stage(app.state,result["run_id"],require_file_review=True,allow_conflicts=False))
                    approved=app.view("events");report["scratch_approval_seconds"]=approval_time
                    report["approved_event_ids_match"]=set(r["Event_Key"] for r in approved)==set(ids)
                    _,querytime=measure(lambda:filter_rows(approved,str(approved[0].get("Document No.","")),"Document No."))
                    report["query_seconds"]=querytime
                    try:
                        fields=ordered_fields(approved,"events");parts=partition_plan(approved,fields)
                        data,exporttime=measure(lambda:partition_export(approved,fields) if len(parts)>1 else export_bytes(approved,fields,"xlsx"))
                        with zipfile.ZipFile(io.BytesIO(data)) as z:
                            assert z.testzip() is None
                            if len(parts)==1:assert "xl/tables/table1.xml" in z.namelist()
                            else:
                                manifest=json.loads(z.read("manifest.json"))
                                assert manifest["rows"]==len(approved) and sum(p["rows"] for p in manifest["parts"])==len(approved)
                                for p in manifest["parts"]:
                                    with zipfile.ZipFile(io.BytesIO(z.read(p["file"]))) as part:
                                        assert part.testzip() is None and "xl/tables/table1.xml" in part.namelist()
                        report.update({"xlsx_seconds":exporttime,"xlsx_bytes":len(data),"xlsx_structural":"PASS","xlsx_parts":len(parts),"xlsx_links":link_summary(approved,fields)})
                    except Exception as exc:report["xlsx_structural"]="FAIL: "+type(exc).__name__
                    # Alternate paired modes against the same approved baseline, no approval between trials.
                    trials={"legacy":[],"cached":[]}; signatures={"legacy":[],"cached":[]}
                    for mode in ("legacy","cached","cached","legacy","legacy","cached"):
                        nxt,elapsed=measure(lambda:stage_runtime_update(data_dir=root,state_dir=app.state,config_dir=app.config,full_rescan=False,reuse_raw_profiles=mode=="cached"))
                        stage=app.state/"staging"/nxt["run_id"]
                        sig={key:hashlib.sha256((stage/key).read_bytes()).hexdigest() for key in ("records.jsonl","flags.json","source_decisions.json","record_changes.json","cache_index.json")}
                        manifest=json.loads((stage/"manifest.json").read_text(encoding="utf-8"));manifest.pop("run_id",None)
                        sig["manifest"]=hashlib.sha256(json.dumps(manifest,sort_keys=True).encode()).hexdigest()
                        signatures[mode].append(sig)
                        trials[mode].append({"seconds":elapsed,"phases":nxt.get("phase_times"),"events":nxt.get("staged_records"),"source_counts":nxt.get("source_counts")})
                    parity=all(sig==signatures["legacy"][0] for mode in signatures for sig in signatures[mode])
                    report.update({"incremental_trials":trials,"legacy_incremental_median_seconds":statistics.median(t["seconds"] for t in trials["legacy"]),"cached_incremental_median_seconds":statistics.median(t["seconds"] for t in trials["cached"]),"incremental_output_parity":parity})
                    if not parity:raise AssertionError("Cached profiles changed staged output")
                else:report["scratch_approval"]="NOT_RUN: flags or record identity discrepancy"
            finally:app.lock.close()
    except Exception as exc:report.update({"status":"ERROR","error_type":type(exc).__name__})
    report["source_hashes_unchanged"]=hashes(root)==before
    if not report["source_hashes_unchanged"]:raise RuntimeError("DATA source hash changed")
    return report
if __name__=="__main__":
    report=run()
    Path("v2-corpus-benchmark.json").write_text(json.dumps(report,indent=2),encoding="utf-8")
    # Detailed coordinate/shape evidence is kept in the private workflow
    # artifact; ordinary logs contain only aggregate counts.
    summary=dict(report)
    if "coverage_investigation" in summary:
        summary["coverage_investigation"]={"group_count":summary["coverage_investigation"]["group_count"],"detail":"See protected benchmark artifact; no raw source cell values."}
    print(json.dumps(summary,indent=2))
