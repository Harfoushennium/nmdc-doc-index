"""NMDC V2 standalone integration candidate. Existing engine owns approved data."""
from __future__ import annotations
import multiprocessing
import argparse, csv, hashlib, hmac, io, json, os, re, secrets, shlex, shutil, sys, threading, time, webbrowser, zipfile
from datetime import datetime
from functools import lru_cache
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit, parse_qs
import xlsxwriter
from nmdc_profiler.excel_bridge import load_approved_state, load_latest_stage, build_document_rows, build_revision_rows, build_flag_rows, build_history_rows, resolve_document_target
from nmdc_profiler.extractor import OUTPUT_FIELDS
from nmdc_profiler.file_review import affected_files, save_file_review, validated_review, _baseline, merge_deferred_files
from nmdc_profiler.update_engine import approve_stage, reject_stage, hold_stage, _write_json_atomic, stage_update, _read_jsonl, _index_records, _canonical_record, _append_log, utc_now
from nmdc_profiler.runtime_engine import stage_runtime_update
from nmdc_profiler.runtime_admin import undo_last_approval, reset_runtime_state
from nmdc_profiler.source_access import install_resilient_source_access
from nmdc_profiler.layout_compat import install_layout_compatibility
from nmdc_profiler.review_decisions import apply_review_decisions
from nmdc_profiler.source_selection import set_source_selection, set_source_selections_from_file, read_source_exclusions
from nmdc_profiler.rules import load_rules
from v2.recovery import create_bundle, restore_to_new_workspace, inventory, reset_workspace, undo_approval, assert_workspace_paths, list_verified_backups, restore_approved_version
from v2.migration_preview import preview_package
from v2.migration import import_package
from v2 import unchanged
from v2.read_model import ReadModel, apply_filters
from v2 import custom_fields
from v2.export_policy import preview_token, link_exceptions, date_exceptions
from v2.flag_review import FlagReview, fingerprint
from v2.native_dialogs import pick_path
from v2 import source_roots
from nmdc_profiler import source_scope
from v2 import extraction_coverage
from v2 import classification_studio
from v2 import excel_multisheet
from v2 import excel_updater
from v2 import ai_support
from collections import Counter

ROOT = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
WEB = ROOT / "v2"


def package_identity():
    """Display the delivered package's declared identity, never a workspace setting."""
    if not getattr(sys,"frozen",False):
        return {"revision":"","contract":"RC-NMDC-UX-001","kind":"source/test"}
    path=Path(sys.executable).resolve().parent/"manifest.json"
    try:
        manifest=json.loads(path.read_text(encoding="utf-8"))
        revision=str(manifest.get("commit",""))
        if not re.fullmatch(r"[a-f0-9]{40}",revision):
            raise ValueError("invalid package commit")
        return {"revision":revision,"contract":str(manifest.get("ux_contract","UNSPECIFIED")),"kind":"packaged candidate"}
    except (OSError,ValueError,TypeError,AttributeError):
        return {"revision":"","contract":"UNVERIFIED","kind":"unidentified build"}


CORE = {"events": ["Project No.", "Document No.", "Revision", "Event_Key", "Source File", "Source Sheet", "Source Row", "Original_Hyperlink_Target", "Source Workbook Path", "Document Link"],
        "documents": ["Project No.", "Document No.", "Global Document Key", "Source File", "Source Sheet", "Source Row", "Source Workbook Path", "Original_Hyperlink_Target", "Document Link"],
        "revisions": ["Project No.", "Document No.", "Revision", "Revision Key", "Source File", "Source Sheet", "Source Row", "Source Workbook Path", "Original_Hyperlink_Target", "Document Link"]}
class WorkspaceLock:
    def __init__(self, root):
        self.f = (root / ".writer.lock").open("a+b")
        try:
            # Reading the lock byte itself raises on Windows while another writer holds it.
            # Inspect metadata only; all lock-file operations are inside the close-on-error guard.
            if os.fstat(self.f.fileno()).st_size==0:
                self.f.write(b"0"); self.f.flush()
            self.f.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(self.f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            self.f.close()
            raise ValueError("This workspace is already open.")
    def close(self): self.f.close()

def read_json(p, default):
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else default

def ordered_fields(rows, scope):
    base = list(OUTPUT_FIELDS) if scope == "events" else list(custom_fields.DOC_COLUMNS) if scope=="documents" else ["Flag Level","Project No.","Document No.","Document Title","Revision","Is Latest Revision","Revision Key","Document Link","Source File","Source Sheet","Source Row","Source Cell"]
    return list(dict.fromkeys(base + [k for r in rows for k in r] + CORE[scope]))

def filter_rows(rows, query="", column="", sort="", desc=False):
    tokens = []
    for m in re.finditer(r'(-?)"([^"]+)"|([^\s+]+)',query):
        if m.group(2) is not None: tokens.append((bool(m.group(1)),True,m.group(2).casefold()))
        else:
            value=m.group(3)
            if value=="-": continue
            tokens.append((value.startswith("-"),False,value.lstrip("-").casefold()))
    def matches(row):
        values=[str(row.get(column,"")).casefold()] if column else [str(v).casefold() for v in row.values()]
        text=" ".join(values)
        return all((not found if negative else found) for negative,exact,value in tokens
                   for found in [value in values if exact else value in text])
    result = [r for r in rows if matches(r)] if tokens else list(rows)
    if sort: result.sort(key=lambda r: str(r.get(sort, "")).casefold(), reverse=desc)
    return result

MAX_EXCEL_ROWS=1048575
MAX_EXCEL_LINKS=65530
LINK_FIELDS=("Document Link","Source Workbook Path")
def excel_target(value):
    return _excel_target(value) if isinstance(value,str) else None

@lru_cache(maxsize=8192)
def _excel_target(value):
    # Never turn arbitrary schemes or relative paths into active links.
    # External link syntax is generated by the application, not trusted from input.
    if not isinstance(value,str) or not value or len(value)>2079 or any(ord(ch)<32 for ch in value):return None
    if value.startswith(("https://","http://")):
        try:
            u=urlsplit(value)
            return value if u.hostname and not u.username and not u.password else None
        except ValueError:return None
    if "#" in value or any(ch in value for ch in '<>|"?*'):return None
    if re.match(r"^[A-Za-z]:[\\/]",value) or re.match(r"^\\\\[^\\]+\\[^\\]+\\",value):
        # Keep paths to potentially executable files as text, not clickable.
        if Path(value.replace("\\","/")).suffix.lower() in (".exe",".com",".bat",".cmd",".ps1",".vbs",".js",".lnk",".msi",".scr",".hta"):return None
        return "external:"+value.replace("/","\\")
    return None
@lru_cache(maxsize=4096)
def excel_date(value):
    try:
        date=datetime.strptime(value,"%Y-%m-%d")
        return date if date.year>=1900 else None
    except ValueError:return None

def native_link(row,fields):
    return sum(excel_target(row.get(k)) is not None for k in LINK_FIELDS if k in fields)
def link_summary(rows,fields):
    return {k:{"native":sum(excel_target(r.get(k)) is not None for r in rows),
               "literal_unverified":sum(bool(r.get(k)) and excel_target(r.get(k)) is None for r in rows),
               "empty":sum(not r.get(k) for r in rows)} for k in LINK_FIELDS if k in fields}

def partition_plan(rows,fields,row_limit=MAX_EXCEL_ROWS,link_limit=MAX_EXCEL_LINKS):
    if len(fields)>16384:raise ValueError("Too many Excel columns")
    result=[];start=0;links=0
    for i,r in enumerate(rows):
        count=native_link(r,fields)
        if count>link_limit:raise ValueError('A single row exceeds the hyperlink limit')
        if i-start>=row_limit or links+count>link_limit:
            result.append((start,i));start=i;links=0
        links+=count
    if start<len(rows) or not rows:result.append((start,len(rows)))
    return result

def _export_row_key(row, fields):
    for key in ("Event_Key", "Revision Key", "Revision_Key", "Global Document Key", "Global_Document_Key"):
        value = row.get(key)
        if value not in (None, ""):
            return str(value)
    return json.dumps({k: row.get(k, "") for k in fields}, sort_keys=True, ensure_ascii=False, default=str)

def partition_export(rows, fields, row_limit=MAX_EXCEL_ROWS, link_limit=MAX_EXCEL_LINKS):
    parts=partition_plan(rows,fields,row_limit=row_limit,link_limit=link_limit)
    if len(parts)<2:raise ValueError("Partitioning is not required")
    ordered_keys=[_export_row_key(r,fields) for r in rows]
    manifest_parts=[]
    b=io.BytesIO()
    with zipfile.ZipFile(b,"w",compression=zipfile.ZIP_STORED) as z:
        for i,(start,end) in enumerate(parts,1):
            chunk=rows[start:end]
            part_bytes=export_bytes(chunk,fields,"xlsx")
            filename=f"NMDC_INDEX_{i:03d}.xlsx"
            z.writestr(filename,part_bytes)
            manifest_parts.append({
                "file":filename,
                "rows":end-start,
                "start_row":start+1,
                "end_row":end,
                "bytes":len(part_bytes),
                "sha256":hashlib.sha256(part_bytes).hexdigest(),
                "native_links":sum(native_link(r,fields) for r in chunk),
                "keys_sha256":hashlib.sha256(json.dumps(ordered_keys[start:end],ensure_ascii=False).encode("utf-8")).hexdigest(),
            })
        manifest={
            "rows":len(rows),
            "fields":list(fields),
            "keys_sha256":hashlib.sha256(json.dumps(ordered_keys,ensure_ascii=False).encode("utf-8")).hexdigest(),
            "parts":manifest_parts,
        }
        z.writestr("manifest.json",json.dumps(manifest,indent=2))
    return b.getvalue()

def export_bytes(rows, fields, fmt):
    if fmt == "json":
        return json.dumps([{k:r.get(k,"") for k in fields} for r in rows], ensure_ascii=False, default=str).encode("utf-8")
    if fmt == "csv":
        b=io.StringIO(newline=""); w=csv.DictWriter(b,fieldnames=fields); w.writeheader()
        # CSV has no text-cell metadata: neutralize spreadsheet-formula prefixes explicitly.
        def safe(v):
            s=str(v) if v is not None else ""
            return "'" + s if s.lstrip().startswith(("=", "+", "-", "@")) else s
        w.writerows({k:safe(r.get(k,"")) for k in fields} for r in rows)
        return b.getvalue().encode("utf-8-sig")
    if fmt != "xlsx": raise ValueError("Unknown export format")
    if len(rows)>MAX_EXCEL_ROWS or len(fields)>16384: raise ValueError("Excel limits exceeded. Preview and explicitly confirm partitioned export.")
    if not fields: raise ValueError("Select at least one output field.")
    if sum(native_link(r,fields) for r in rows)>MAX_EXCEL_LINKS:
        raise ValueError("Native hyperlink limit exceeded. Preview and explicitly confirm partitioned export.")
    out=io.BytesIO()
    with xlsxwriter.Workbook(out, {"in_memory":True,"strings_to_formulas":False,"strings_to_urls":False}) as book:
        ws=book.add_worksheet("INDEX"); date_fmt=book.add_format({"num_format":"dd/mm/yyyy"}); links=0
        for i,row in enumerate(rows,1):
            for j,k in enumerate(fields):
                v=row.get(k,"")
                if isinstance(v,(dict,list)): v=json.dumps(v,ensure_ascii=False)
                if isinstance(v,str) and len(v)>32767: raise ValueError("Cell exceeds Excel text limit: "+k)
                if k in ("Event Date","Latest Event Date","Source Modified Date") and isinstance(v,str) and len(v)==10:
                    dt=excel_date(v)
                    if dt is not None:
                        # Excel's 1900 system contains the fictional 29 February.
                        serial=(dt-datetime(1899,12,31)).days+(1 if dt>=datetime(1900,3,1) else 0)
                        ws.write_number(i,j,serial,date_fmt);continue
                target=excel_target(v) if k in LINK_FIELDS else None
                if target is not None:
                    rc=ws.write_url(i,j,target,string=v)
                    if rc!=0:raise ValueError("Excel hyperlink write rejected: "+k)
                    links+=1;continue
                # Unsupported targets are retained literally and counted in the export preview.
                # Explicit string writes also prevent array-formula syntax from being interpreted.
                if isinstance(v,str):
                    if not v:continue
                    rc=ws.write_string(i,j,v)
                else:rc=ws.write(i,j,v)
                if rc != 0: raise ValueError("Excel cell write rejected: "+k)
        if ws.add_table(0,0,max(1,len(rows)),len(fields)-1,{"name":"NMDCIndex","columns":[{"header":k} for k in fields]}) != 0:
            raise ValueError("Excel table creation failed")
        ws.freeze_panes(1,0); ws.set_column(0,len(fields)-1,18)
    return out.getvalue()

class ScanCancelled(Exception): pass

class App:
    def __init__(self, workspace, *, native_host=False):
        self.native_host=bool(native_host)
        self.root=assert_workspace_paths(workspace); self.root.mkdir(parents=True,exist_ok=True)
        self.lock=WorkspaceLock(self.root)
        self.state=self.root/"state"; self.config=self.root/"config"; self.config.mkdir(exist_ok=True)
        for p in (ROOT/"config").glob("*.csv"):
            dest=self.config/p.name
            if not dest.exists(): shutil.copy2(p,dest)
        self.settings_path=self.root/"settings.json"
        self.settings=read_json(self.settings_path, {})
        if (self.root/"scope-switch.json").exists(): self.swap_source_scope(None)
        self.guard=threading.RLock(); self.job_path=self.root/"job.json"; self.job=read_json(self.job_path,{"status":"idle"}); self.cache={}; self.pending_exports={}; self.token=secrets.token_urlsafe(32); self.cancel=threading.Event()
        if self.job.get("status")=="running":
            self.settings["requires_rescan"]=True;self.save_settings()
            self.job={"status":"interrupted","message":"Previous scan interrupted. Run a new scan before approval."}
            _write_json_atomic(self.job_path,self.job)
            _append_log(self.state,{"event":"SCAN_INTERRUPTED","at":utc_now()})
        if (self.state/"approved"/"current.json").is_file():self.prepare_views()
    def save_settings(self): _write_json_atomic(self.settings_path,self.settings)
    def save_job(self,job):
        _write_json_atomic(self.job_path,job)
        self.job=job
    def source(self):
        v=self.settings.get("data_dir")
        if not v: raise ValueError("Select the DATA folder first.")
        p=Path(v).resolve()
        if not p.is_dir(): raise ValueError("Source folder is unavailable.")
        if self.root==p or self.root in p.parents or p in self.root.parents:
            raise ValueError("Source and workspace must be separate.")
        return p
    def idle(self):
        if self.job["status"]=="running": raise ValueError("A processing job is active.")
    def select(self,body=None):
        self.idle();self.require_clean_review()
        value=pick_path(body,"Select NMDC DATA folder",allow_tk=not self.native_host)
        if not value: return self.settings
        previous=self.settings.get("data_dir")
        if previous and Path(previous).resolve()!=Path(value).resolve() and (self.state/"approved"/"current.json").exists() and self.settings.get("workflow_mode")!="new":
            raise ValueError("Existing approved data belongs to another source. Use an isolated workspace.")
        self.settings["data_dir"]=value
        try:self.source()
        except Exception:
            if previous: self.settings["data_dir"]=previous
            else:self.settings.pop("data_dir",None)
            raise
        if not previous or Path(previous).resolve()!=Path(value).resolve():
            self.settings["requires_rescan"]=True
            if "source_roots" in self.settings:
                self.settings["source_roots"]=[{"id":source_roots._root_id(str(self.source())),"path":str(self.source()),"enabled":True,"note":""}]
        self.save_settings(); return self.settings
    def require_clean_review(self):
        run=read_json(self.state/'staging'/'latest.json',{}).get('run_id','')
        if run and read_json(self.state/'staging'/run/'web_draft.json',{}).get('dirty'):
            raise ValueError('Save or explicitly discard the current review draft before continuing.')
        if run and read_json(self.state/'staging'/run/'flag_review.json',{}).get('dirty'):
            raise ValueError('Save the current flag review draft before continuing.')
    def additional_source_roots(self):
        enabled=[Path(r["path"]).resolve() for r in self.list_source_roots() if r.get("enabled")]
        if not enabled:
            return []
        if enabled[0]!=self.source():
            raise ValueError("Primary source configuration changed; review selected folders.")
        for root in enabled:
            if root==self.root or self.root in root.parents or root in self.root.parents:
                raise ValueError("Source and workspace must be separate.")
        return enabled[1:]
    def require_supported_scan_scope(self):
        if self.settings.get("workflow_mode") == "new":
            return
        prior_root = self.approved().get("manifest", {}).get("data_dir", "")
        selected = self.settings.get("data_dir", "")
        if prior_root and selected and Path(prior_root).resolve() != Path(selected).resolve():
            migration = read_json(self.root / "migration-manifest.json", {})
            remap = migration.get("source_remap", {}) if migration.get("approved_run") == self.approved().get("run_id") else {}
            if not remap.get("root") or Path(remap["root"]).resolve() != Path(selected).resolve():
                raise ValueError("Selected source differs from the approved index source. Use an isolated workspace; do not reinterpret prior records as removals.")
    def start(self,full):
        self.idle(); self.require_clean_review(); self.require_supported_scan_scope()
        self.cancel.clear()
        studio_at_start=self.classification_studio_config()
        custom_at_start=self.custom_fields()
        new_search=self.settings.get("workflow_mode")=="new"
        full=bool(full or new_search)
        was_dirty=bool(self.settings.get("requires_rescan")) or studio_at_start!=self.approved_studio_config() or custom_at_start!=self.approved_custom_fields()
        self.settings["requires_rescan"]=True;self.save_settings()
        try:
            src=self.source(); extra_roots=self.additional_source_roots()
            source_scope.scope_map(src,extra_roots)
        except (OSError,ValueError) as exc:
            self.save_job({"status":"error","message":str(exc)})
            raise
        self.save_job({"status":"running","mode":"full" if full else "incremental","started":time.time(),"phase":"Starting","current":0,"total":0})
        def checkpoint(phase,current,total):
            with self.guard:
                if self.cancel.is_set():raise ScanCancelled("Cancelled before publishing proposal")
                self.job.update(phase=phase,current=current,total=total)
        def work():
            try:
                install_resilient_source_access(); install_layout_compatibility()
                build=unchanged.build_identity()
                checkpoint("Verify source identity",0,0)
                result=None
                if not full and not was_dirty:
                    result=unchanged.check(self.state,src,self.config,build,extra_roots)
                if result is None:
                    before=unchanged.inputs(src,self.config,build,extra_roots)
                    proof_state={"after":None,"input_proof":False,"requires_rescan":False}
                    def pre_publish(stage_dir,summary):
                        _write_json_atomic(stage_dir / "classification_studio.json", studio_at_start)
                        _write_json_atomic(stage_dir / "custom_fields.json", custom_at_start)
                        if self.classification_studio_config()!=studio_at_start or self.custom_fields()!=custom_at_start:
                            proof_state["requires_rescan"]=True
                        try:
                            after=unchanged.inputs(src,self.config,build,extra_roots)
                            proof_state["after"]=after
                            proof_state["input_proof"]=unchanged.stage_proof(self.state,str(summary.get("run_id","") or stage_dir.name),before,after,self.config)
                        except (OSError,ValueError,KeyError,TypeError):
                            proof_state["input_proof"]=False;proof_state["requires_rescan"]=True
                        if before!=proof_state["after"]:
                            proof_state["requires_rescan"]=True
                        return summary
                    result=stage_runtime_update(data_dir=src,state_dir=self.state,config_dir=self.config,full_rescan=full,reuse_raw_profiles=True,checkpoint=checkpoint,verify_source_content=True,extraction_workers=min(4,os.cpu_count() or 1),finalize_stage=pre_publish,new_search=new_search,additional_roots=extra_roots,audit_coverage=True)
                    result["input_proof"]=proof_state["input_proof"]
                    if proof_state["requires_rescan"]:
                        result["requires_rescan"]=True
                with self.guard:
                    if self.cancel.is_set() and self.job.get("phase")!="Publish proposal":raise ScanCancelled("Cancelled before completing scan")
                    self.save_job({"status":"complete","result":result})
                    self.settings["requires_rescan"]=bool(result.get("requires_rescan"));self.save_settings()
            except ScanCancelled as exc:
                with self.guard:self.save_job({"status":"cancelled","message":str(exc)})
            except Exception as exc:
                with self.guard:self.save_job({"status":"error","message":str(exc)})
        threading.Thread(target=work,daemon=True).start()
        return self.job
    def cancel_job(self):
        if self.job["status"]!="running":raise ValueError("No running scan")
        if self.job.get("phase")=="Publish proposal":raise ValueError("Publishing is already in progress; wait for completion.")
        self.cancel.set();self.job["cancel_requested"]=True;return self.job
    def invalidate(self):
        for model in self.cache.get("models",{}).values():model.close()
        self.cache={}
    def approved(self):
        marker=self.state/"approved"/"current.json"
        if marker.exists():
            run=str(read_json(marker,{}).get("run_id",""))
            if not re.fullmatch(r"[A-Za-z0-9_-]+",run):raise ValueError("Unsafe approved run pointer")
            base=self.state/"approved"/"versions"
            version=base/run
            if not version.resolve().is_relative_to(base.resolve()) or version.is_symlink():raise ValueError("Approved version escapes workspace")
        key=marker.read_bytes() if marker.exists() else b"legacy"
        if self.cache.get("key")!=key:
            self.invalidate()
            a=load_approved_state(self.state)
            self.cache={"key":key,"approved":a,"views":{},"models":{}}
        return self.cache["approved"]
    def view(self,scope):
        a=self.approved(); views=self.cache["views"]
        if scope not in CORE: raise ValueError("Unknown view")
        if scope not in views:
            raw=a["records"]
            rows=[dict(r) for r in (raw if scope=="events" else build_document_rows(raw) if scope=="documents" else build_revision_rows(raw))]
            if scope=="documents":
                classification_studio.enrich_documents(rows,self.approved_studio_config())
            source_root=a.get("manifest",{}).get("data_dir","")
            migration = read_json(self.root / "migration-manifest.json", {})
            remap = migration.get("source_remap", {}) if migration.get("approved_run") == a["run_id"] else {}
            if scope!="events":
                by_source={(r.get("Source File"),r.get("Source Sheet"),str(r.get("Source Row"))):r for r in raw}
                for r in rows:
                    orig=by_source.get((r.get("Source File"),r.get("Source Sheet"),str(r.get("Source Row"))),{})
                    r["Original_Hyperlink_Target"]=orig.get("Original_Hyperlink_Target","")
                    if not r.get("Document Link"):r["Document Link"]=orig.get("Document Link","")
            for r in rows:
                source_file = str(r.get("Source File", ""))
                workbook_root, original_rel = source_scope.original_location(source_file,a.get("manifest",{}))
                if source_file in remap.get("workbooks", {}): workbook_root=remap["root"]
                r["Source Workbook Path"] = str(Path(workbook_root) / original_rel) if workbook_root else source_file
                if r.get("Document Link"):
                    r["Document Link"] = resolve_document_target(r["Document Link"], original_rel, workbook_root)
            if scope=="documents":
                custom_fields.enrich(rows,self.approved_custom_fields())
            views[scope]=rows
        return views[scope]
    def view_fields(self,scope,rows=None):
        fields=ordered_fields(self.view(scope) if rows is None else rows,scope)
        if scope=="documents":
            studio_cols=[str(f.get("heading") or f.get("name")) for f in sorted(self.approved_studio_config().get("fields",[]),key=lambda x:int(x.get("position",100))) if f.get("enabled",True)]
            fields=list(dict.fromkeys(fields+[f["Field Name"] for f in self.approved_custom_fields()["fields"]]+studio_cols))
        return fields
    def query_page(self,scope,query="",column="",sort="",desc=False,filters=None,page=0,group=""):
        rows=self.view(scope);models=self.cache["models"]
        if scope not in models:models[scope]=ReadModel(rows,self.view_fields(scope,rows))
        model=models[scope]
        try:return model.page(query,column,sort,desc,filters,page,group)
        except NotImplementedError:
            if sort and sort not in model.fields:raise ValueError("Unknown sort field")
            if group and group not in model.fields:raise ValueError("Unknown grouping field")
            matched=apply_filters(filter_rows(rows,query,column),filters or {},model.fields)
            groups=[]
            if group:
                counts=Counter();labels={}
                for r in matched:
                    raw=r.get(group,"")
                    key=str(raw).casefold()
                    counts[key]+=1
                    if key not in labels:labels[key]=raw
                groups=[{"value":labels[k],"count":v} for k,v in sorted(counts.items(),key=lambda kv:(-kv[1],kv[0]))[:100]]
            if sort:matched.sort(key=lambda r:str(r.get(sort,"")).casefold(),reverse=desc)
            return {"count":len(matched),"fields":model.fields,"rows":matched[page*100:(page+1)*100],"groups":groups}
    def register_page(self, params):
        """Search exactly the approved INDEX rows used for standard Excel delivery."""
        run=self.approved()["run_id"]
        if not run or self.settings.get("workflow_mode")=="new":
            raise ValueError("Choose the existing index or approve a new index first.")
        models=self.cache["models"]
        if "register" not in models:
            data=self.multisheet_datasets()
            rows=data["index_rows"]
            self.cache["group_columns"]=[k for k in data["index_fields"] if k not in excel_multisheet.INDEX_BASE_FIELDS]
            self.cache["facets"]={key:sorted({str(row[key]) for row in rows if row.get(key)})
                for key in ("Project No.","Source Family","Discipline","Category",*self.cache["group_columns"])}
            models["register"]=ReadModel(rows,data["index_fields"])
        model=models["register"]
        query=params.get("q","").strip()
        filters=json.loads(params.get("filters","{}"))
        offset=max(0,int(params.get("page","0")))
        sort=params.get("sort","Document No.")
        descending=params.get("desc")=="1"
        if sort not in model.fields:
            raise ValueError("Choose an available register column.")
        try:
            result=model.page(query,"",sort,descending,filters,offset)
        except NotImplementedError:
            matched=apply_filters(filter_rows(model.rows,query,"",sort,descending),filters,model.fields)
            result={"rows":matched[offset*100:offset*100+100],"count":len(matched)}
        return {"run":run,"rows":result["rows"],"count":result["count"],
                "total":len(model.rows),"facets":self.cache["facets"],"columns":self.cache["group_columns"]}

    def document_history(self, run, document="", revision="", selected="", page=0):
        """Use the same canonical events and chronology as the three-sheet export."""
        if not run or self.approved()["run_id"] != run:
            raise ValueError("Approved index changed. Refresh Results to see the current history.")
        events = self.view("events")
        if revision:
            # The legacy revision view exposes only the revision key. Never guess
            # from a document number, which can be reused in other projects.
            keys = {row.get("Global_Document_Key") for row in events
                    if row.get("Revision_Key") == revision}
            if len(keys) != 1 or (document and document not in keys):
                raise ValueError("Revision does not identify a unique approved document.")
            document = keys.pop()
        if not document:
            raise ValueError("Missing document identity.")
        matched = [row for row in events if row.get("Global_Document_Key") == document]
        if not matched:
            raise ValueError("Document not found in the approved index.")
        data = excel_multisheet.normalize_multisheet_datasets(matched)
        transactions = data["transaction_rows"]
        if selected:
            transactions = [row for row in transactions if row["Revision_Key"] == selected]
            if not transactions:
                raise ValueError("Revision not found in this document.")
        if page < 0 or page * 100 >= len(transactions):
            raise ValueError("Invalid history page.")
        transactions.sort(key=lambda row: str(row.get("Event Date") or ""), reverse=True)
        return {"document": data["index_rows"][0], "revisions": data["revision_rows"],
                "warnings": data["ambiguity_flags"], "count": len(transactions),
                "events": transactions[page * 100:(page + 1) * 100]}

    def prepare_views(self):
        # This work belongs to measured startup/promotion, before the UI becomes
        # ready. Queries never construct a cold model after a normal approval.
        for scope in CORE:
            rows=self.view(scope)
            self.cache["models"][scope]=ReadModel(rows,self.view_fields(scope,rows))
    def list_source_roots(self):
        return source_roots.normalize_roots(self.settings,self.root)
    def mutate_source_roots(self,body):
        self.idle();self.require_clean_review()
        action=str(body.get("action","")).strip().lower()
        if action=="add":
            value=pick_path(body,"Select NMDC source DATA folder",allow_tk=not self.native_host)
            if not value:return {"cancelled":True,"roots":self.list_source_roots()}
            roots=source_roots.add_source_root(self.settings,self.root,value,body.get("note",""))
            self.save_settings()
            return {"roots":roots,"settings":self.settings}
        roots=source_roots.update_source_roots(self.settings,self.root,action,body.get("ids"),body.get("enabled"))
        self.save_settings()
        return {"roots":roots,"settings":self.settings}
    def swap_source_scope(self,mode):
        # Journal both sides of the folder/config change. A crash between the two
        # atomic replacements must not leave a previous workspace's exclusions.
        exclusions=self.config/"source_exclusions.csv"
        journal=self.root/"scope-switch.json"
        if mode:
            before=exclusions.read_text(encoding="utf-8") if exclusions.exists() else ""
            if mode=="new":
                self.settings["previous_exclusions"]=before
                target="Relative_Path,Enabled,Reason,Owner_Note\n"
            else:
                target=self.settings.pop("previous_exclusions",before)
            _write_json_atomic(journal,{"settings":self.settings,"exclusions":target})
        record=read_json(journal,None)
        if record is None:return
        tmp=self.config/("scope-"+secrets.token_hex(8)+".tmp")
        try:
            with tmp.open("x",encoding="utf-8",newline="") as handle:
                handle.write(record["exclusions"])
            os.replace(tmp,exclusions)
            self.settings=record["settings"]
            self.save_settings()
            journal.unlink()
        finally:tmp.unlink(missing_ok=True)

    def set_workflow_mode(self,body):
        self.idle();self.require_clean_review()
        mode=str(body.get("mode","")).strip().lower()
        if mode not in ("new","update"):raise ValueError("Workflow mode must be 'new' or 'update'.")
        approved=self.approved()
        if mode=="update" and not approved["run_id"]:
            raise ValueError("No approved index exists yet; start a New Search or import a legacy workspace first.")
        previous=self.settings.get("workflow_mode","update" if approved["run_id"] else "")
        if mode!=previous:
            if self.proposal().get("run"):
                raise ValueError("Resolve or reject the current proposal before switching search mode.")
            keys=("data_dir","source_roots","source_roots_undo")
            if mode=="new" and approved["run_id"]:
                # Retain the old source selection so cancellation can return to
                # the approved index without mixing source namespaces.
                self.settings["new_search_previous_sources"]={k:self.settings.pop(k) for k in keys if k in self.settings}
            elif mode=="update" and previous=="new":
                old=self.settings.pop("new_search_previous_sources",None)
                if old is not None:
                    for k in keys:self.settings.pop(k,None)
                    self.settings.update(old)
            self.settings["requires_rescan"]=True
        self.settings["workflow_mode"]=mode
        if mode!=previous and approved["run_id"]:
            self.swap_source_scope(mode)
        else:self.save_settings()
        return {"workflow_mode":mode,"settings":self.settings}
    def discover_files(self):
        self.idle()
        roots=self.list_source_roots()
        approved=[] if self.settings.get("workflow_mode")=="new" else self.approved()["records"]
        excl={k:{"excluded":True,"note":v.get("Owner_Note") or v.get("Reason","")} for k,v in read_source_exclusions(self.config/"source_exclusions.csv").items()}
        return extraction_coverage.discover_sources(roots,approved,excl)
    def coverage_report(self):
        self.idle()
        roots=self.list_source_roots()
        records=[] if self.settings.get("workflow_mode")=="new" else self.approved()["records"]
        latest=load_latest_stage(self.state)
        if latest.get("run_id") and latest.get("decision",{}).get("decision","") not in ("APPROVED","REJECTED"):
            evidence=latest["stage_dir"]/"coverage-evidence.json"
            if evidence.is_file():return read_json(evidence,{})
            staged_jsonl=latest["stage_dir"]/"records.jsonl"
            if staged_jsonl.is_file():records=_read_jsonl(staged_jsonl)
        approved_run=self.approved().get("run_id")
        if approved_run and self.settings.get("workflow_mode")!="new":
            version=self.state/"approved"/"versions"/approved_run
            evidence=version/"coverage-evidence.json"
            if evidence.is_file():
                report=read_json(evidence,{})
                deferred=read_json(version/"approval.json",{}).get("deferred_files",[])
                report["deferred_files"]=deferred
                for workbook in report["workbooks"]:
                    if workbook["source_file"] in deferred:workbook["coverage_status"]="DEFERRED_PROPOSAL"
                return report
        results=[]
        enabled=[Path(r["path"]) for r in roots if r.get("enabled")]
        for i,rp in enumerate(enabled):
            if not rp.is_dir():continue
            prefix="" if i==0 else source_scope.root_namespace(rp)+"/"
            for wb in sorted(p for p in rp.rglob("*") if p.is_file() and p.suffix.lower() in extraction_coverage.EXCEL_EXTS):
                if wb.name.startswith("~$"):continue
                rel=prefix+wb.relative_to(rp).as_posix()
                results.append(extraction_coverage.audit_workbook_coverage(wb,rel,records))
        return {"workbooks":results,"total":len(results),"issues":sum(len(w["flags"]) for w in results)}
    def classification_studio_config(self):
        return classification_studio.load_studio(self.config)
    def approved_studio_config(self):
        run=self.approved().get("run_id","")
        if not run:
            return classification_studio.default_studio_config()
        return classification_studio.load_studio(self.state / "approved" / "versions" / run)
    def studio_preview_documents(self):
        stage=load_latest_stage(self.state)
        if stage.get("run_id") and stage.get("decision",{}).get("decision","") not in ("APPROVED","REJECTED"):
            return build_document_rows(stage["records"])
        return [] if self.settings.get("workflow_mode")=="new" else build_document_rows(self.approved()["records"])
    def save_classification_studio(self,body):
        self.idle(); self.require_clean_review()
        legacy={x["Field Name"].casefold() for x in self.custom_fields()["fields"]}
        if any(str(f.get("heading") or f.get("name","")).casefold() in legacy for f in body.get("fields",[])):
            raise ValueError("Classification output heading collides with an existing derived field.")
        saved=classification_studio.save_studio(self.config,body)
        self.settings["requires_rescan"]=True
        self.save_settings()
        self.invalidate()
        _append_log(self.state,{"event":"CLASSIFICATION_STUDIO_SAVED","at":utc_now(),"fields":len(saved.get("fields",[])),"lists":len(saved.get("search_lists",[]))})
        return saved
    def preview_classification_field(self,body):
        self.idle()
        studio=body.get("studio") if isinstance(body.get("studio"),dict) else self.classification_studio_config()
        field=body.get("field")
        if not isinstance(field,dict):raise ValueError("Provide a classification field definition to preview.")
        candidate=classification_studio.with_draft_field(studio,field)
        classification_studio.validate_studio(candidate)
        rows=self.studio_preview_documents()
        result=classification_studio.evaluate_with_dependencies(rows,field,candidate)
        previous={}
        prior_config=self.approved_studio_config() if self.settings.get("workflow_mode")!="new" else {"fields":[]}
        prior_field=next((f for f in prior_config.get("fields",[]) if f.get("id")==field.get("id") and f.get("enabled",True)),None)
        if prior_field:
            prior_rows=build_document_rows(self.approved()["records"])
            previous={r["doc_key"]:r for r in classification_studio.evaluate_with_dependencies(prior_rows,prior_field,prior_config)["rows"]}
        counts=Counter()
        for row in result["rows"]:
            old=previous.get(row["doc_key"])
            row["previous_value"]=old["value"] if old else ""
            row["previous_status"]=old["status"] if old else ""
            impact="NEW_FIELD" if not prior_field else "NEW_DOCUMENT" if not old else "CHANGED" if (old["value"],old["status"])!=(row["value"],row["status"]) else "UNCHANGED"
            row["impact"]=impact
            counts[impact]+=1
        result["impact_counts"]=dict(counts)
        return result
    def import_classification_list(self,body):
        self.idle()
        list_id=str(body.get("id","")).strip() or "list-"+secrets.token_hex(4)
        name=str(body.get("name","")).strip() or "Imported List"
        if "xlsx_base64" in body:return classification_studio.import_search_list_xlsx(body["xlsx_base64"],list_id,name,str(body.get("worksheet","")))
        return classification_studio.import_search_list_text(str(body.get("text","")),list_id,name)
    def workflow_state(self):
        # Called on navigation only. Avoid loading staged records during polling.
        root=self.state/"staging"
        run=read_json(root/"latest.json",{}).get("run_id","")
        prop={"run":""}
        if run and re.fullmatch(r"[A-Za-z0-9_-]+",run) and (root/run).is_dir() and self.job.get("status")!="running":
            decision=read_json(root/run/"decision.json",{}).get("decision","")
            if decision not in ("APPROVED","REJECTED"):
                prop={"run":run}
        wf=source_roots.workflow_progress(self.settings,self.root,self.approved()["run_id"],prop,self.job)
        wf["pending"]=bool(prop["run"])
        return wf

    def dashboard(self):
        self.idle()
        approved=self.approved()
        events=self.view("events");documents=self.view("documents");revisions=self.view("revisions")
        groups={}
        for field in ("Source Family","Discipline","Category"):
            counts=Counter(str(r.get(field) or "UNCLASSIFIED") for r in documents)
            groups[field]=[{"value":k,"count":v} for k,v in sorted(counts.items(),key=lambda item:(-item[1],item[0]))]
        prop=self.proposal()
        portfolio=source_roots.build_project_portfolio(documents,revisions,events)
        wf=source_roots.workflow_progress(self.settings,self.root,approved["run_id"],prop,self.job)
        proposed={"run":prop.get("run",""),"files":len(prop["files"]),"flags":len(prop["flags"])}
        if proposed["run"]:
            stage=load_latest_stage(self.state)
            if stage["run_id"]!=proposed["run"]:
                raise ValueError("Proposal changed. Refresh the dashboard.")
            staged=stage["records"]
            docs=build_document_rows(staged)
            revs=build_revision_rows(staged)
            proposed.update(documents=len(docs),revisions=len(revs),events=len(staged),
                            portfolio=source_roots.build_project_portfolio(docs,revs,staged))
        return {
            "run":approved["run_id"],
            "events":len(events),
            "documents":len(documents),
            "revisions":len(revisions),
            "groups":groups,
            "portfolio":portfolio,
            "source_roots":self.list_source_roots(),
            "workflow":wf,
            "proposed":proposed,
        }
    def save_view(self,body):
        name=str(body.get("name","")).strip();scope=body.get("scope","events")
        if not name or len(name)>100:raise ValueError("Invalid saved view name")
        fields=self.view_fields(scope)
        settings={k:str(body.get(k,"")) for k in ("query","column","sort","group")}
        if any(settings[k] and settings[k] not in fields for k in ("column","sort","group")):raise ValueError("Unknown view field")
        filters=body.get("filters",{});apply_filters([],filters,fields)
        cols=body.get("columns",fields)
        if not isinstance(cols,list) or not cols or any(k not in fields for k in cols):raise ValueError("Invalid columns")
        views=self.settings.setdefault("index_views",{})
        if body.get("delete") is True:views.pop(name,None)
        else:views[name]=dict(settings,scope=scope,desc=body.get("desc") is True,filters=filters,columns=list(dict.fromkeys(cols)))
        self.save_settings();return views
    def _flag_stage(self,stage):
        # Manual evidence shares the same versioned FlagReview machinery as parser flags.
        manual=read_json(stage["stage_dir"]/"manual_extraction_issues.json",[])
        raw=list(stage.get("flags",[]))
        for item in manual:
            raw.append({"level":"REVIEW","code":"MANUAL_EXTRACTION_ISSUE","source":item["Source File"],
                "source_sheet":item.get("Worksheet Name",""),"source_row":item.get("Source Row",""),
                "source_cell":item.get("Source Cell",""),"message":item["Plain-English Problem"],
                "recommended_action":item.get("Recommended User Action",""),
                "user_decision":"NEEDS PARSER/MAPPING FIX","user_comment":item.get("User Comment",""),
                "resolution_status":"OPEN","manual_reference":item.get("Flag ID",""),
                "expected":item.get("Expected",""),"actual":item.get("Actual","")})
        return dict(stage,flags=raw)
    def _flag_rows(self,stage):
        rows=build_flag_rows(stage)
        for row,raw in zip(rows,stage["flags"]):
            if raw.get("manual_reference"):
                row["Manual Reference"]=raw["manual_reference"]
            for k,label in (("expected","Expected"),("actual","Actual"),("affected_count","Affected Count")):
                if k in raw:row[label]=raw[k]
        return rows
    def proposal(self, *, include_counts=False):
        self.idle(); s=load_latest_stage(self.state)
        run=s.get("run_id",""); status=s.get("decision",{}).get("decision","")
        if not run or status in ("APPROVED","REJECTED"): return {"run":"","files":[],"flags":[]}
        files=affected_files(self.state,run)
        # An excluded workbook still exists on disk. Its old contribution must
        # never be discarded as an ordinary CHANGED file.
        staged_sources={row.get("Source File") for row in s["records"]}
        for item in files:
            if item["Removed"] and item["Source File"] not in staged_sources:
                item["Change Type"]="REMOVED"
        saved=read_json(s["stage_dir"]/"file_review.json",{})
        valid=False
        if saved:
            try: validated_review(self.state,run,required=True); valid=True
            except ValueError: pass
        if valid:
            for f in files:
                c=saved["choices"][f["Source File"]]; f["Accept Update?"]=c["accept"]; f["Owner Note"]=c["note"]
        baseline=_baseline(self.state,s["stage_dir"])
        draft=read_json(s["stage_dir"]/"web_draft.json",{})
        version=0;dirty=False
        if draft.get("baseline")==baseline and draft.get("run")==run:
            version=int(draft.get("version",0));dirty=bool(draft.get("dirty",False))
            choices=draft.get("choices",{})
            if dirty and set(choices)=={f["Source File"] for f in files}:
                for f in files:
                    ch=choices[f["Source File"]];f["Accept Update?"]=ch["accept"];f["Owner Note"]=ch["note"]
            elif dirty:raise ValueError("Saved web draft does not match current files")
        flag_stage=self._flag_stage(s)
        review=FlagReview(flag_stage,self._flag_rows(flag_stage),baseline)
        all_flags=list(review.rows)
        routine={"SOURCE_NEW","SOURCE_CHANGED","PARSER_VERSION_CHANGED","CONFIG_CHANGED","CACHE_MISSING","SOURCE_REMOVED"}
        blocking_sources={str(fl.get("Source File","")) for fl in all_flags if fl.get("Flag Code") not in routine or fl.get("User Decision") in ("HOLD FOR REVIEW","NEEDS SOURCE CORRECTION","NEEDS PARSER/MAPPING FIX")}
        for f in files:
            sf=str(f.get("Source File",""))
            has_blocker=sf in blocking_sources
            f["Has Blocker"]=has_blocker
            f["Eligible For Bulk Accept"]=not has_blocker and f.get("Change Type")!="REMOVED"
            if (has_blocker or f.get("Change Type")=="REMOVED") and not valid and not dirty:f["Accept Update?"]=False
        if include_counts:
            # Count events by their actual source family on both sides. A workbook
            # can span multiple groups or change group between snapshots.
            old=[] if s["summary"].get("mode")=="NEW_SEARCH" else self.approved()["records"]
            for key, records in (("Prior events",old),("Proposed events",s["records"])):
                counts={f["Source File"]:Counter() for f in files}
                for row in records:
                    source=row.get("Source File")
                    if source in counts:
                        counts[source][str(row.get("Source Family") or "UNCLASSIFIED")]+=1
                for f in files:
                    f[key]=sum(counts[f["Source File"]].values())
                    f[key+" by group"]=dict(counts[f["Source File"]])
        grouped={}
        for fl in all_flags:
            code=str(fl.get("Flag Code","UNKNOWN"))
            cat="CLASSIFICATION" if "CLASSIF" in code or "UNCLASS" in code else "EXTRACTION"
            key=(cat,code)
            grp=grouped.setdefault(key,{"category":cat,"code":code,"level":str(fl.get("Flag Level","REVIEW")),"count":0,"files":[],"return_stage":"Classification" if cat=="CLASSIFICATION" else "Review"})
            grp["count"]+=1
            sf=str(fl.get("Source File",""))
            if sf and sf not in grp["files"]:grp["files"].append(sf)
        impact={
            "accepted_files":sum(1 for f in files if f.get("Accept Update?") and f.get("Change Type")!="REMOVED"),
            "deferred_files":sum(1 for f in files if not f.get("Accept Update?")),
            "removed_files":sum(1 for f in files if f.get("Accept Update?") and f.get("Change Type")=="REMOVED"),
            "blocking_files":sum(1 for f in files if f.get("Has Blocker")),
        }
        if include_counts:
            # Report creation is evidence of a request, never a resolution.
            impact["parser_reports"]=[item["request_sequence"] for item in _read_jsonl(self.state/"logs"/"history.jsonl")
                                      if item.get("event")=="PARSER_REPORT_CREATED" and item.get("run_id")==run and item.get("request_sequence")]
            impact["unassigned_blockers"]=sorted(blocking_sources-{f["Source File"] for f in files})
        return {"run":run,"files":files,"flags":all_flags,"flag_version":review.payload["version"],"flag_dirty":review.payload["dirty"],"summary":s["summary"],"saved":valid and not dirty,"draft_dirty":dirty,"draft_version":version,"baseline":baseline,"exception_groups":list(grouped.values()),"impact":impact}
    def add_manual_extraction_issue(self,body):
        self.idle();self.require_clean_review(); s=load_latest_stage(self.state)
        run=s.get("run_id","")
        if not run or s.get("decision",{}).get("decision","") in ("APPROVED","REJECTED"):
            raise ValueError("No active staged proposal for manual extraction issue.")
        source_file=str(body.get("source_file","")).strip()
        worksheet=str(body.get("worksheet","")).strip()
        location=str(body.get("location","")).strip()
        expected=str(body.get("expected","")).strip()
        actual=str(body.get("actual","")).strip()
        if not source_file or not expected or not actual:
            raise ValueError("Manual extraction issue requires source_file, expected, and actual.")
        p=self.proposal()
        known={f["relative_path"] for f in s.get("manifest",{}).get("files",[])}|{f["Source File"] for f in p["files"]}
        if source_file not in known:raise ValueError("Manual issue source is not part of this proposal.")
        old_stage=self._flag_stage(s)
        old_review=FlagReview(old_stage,self._flag_rows(old_stage),p["baseline"])
        manual_path=s["stage_dir"]/"manual_extraction_issues.json"
        existing=read_json(manual_path,[])
        issue_id=f"MANUAL-{len(existing)+1:04d}"
        entry={
            "Flag ID":issue_id,
            "Flag Level":"REVIEW",
            "Flag Code":"MANUAL_EXTRACTION_ISSUE",
            "Source File":source_file,
            "Worksheet Name":worksheet or "Not identified",
            "Source Row":location or "—",
            "Source Cell":location or "—",
            "Expected":expected,
            "Actual":actual,
            "Plain-English Problem":f"Manual report: expected '{expected}', observed '{actual}'.",
            "Recommended User Action":"Generate a numbered Parser Fix Report and retry after fix.",
            "User Decision":"NEEDS PARSER/MAPPING FIX",
            "User Comment":str(body.get("comment","")).strip(),
            "Resolution Status":"OPEN",
            "created_at":utc_now(),
        }
        existing.append(entry)
        _write_json_atomic(manual_path,existing)
        updated=self._flag_stage(s)
        ids=[fingerprint([i,r]) for i,r in enumerate(updated["flags"])]
        identity=fingerprint([run,p["baseline"],ids])
        if old_review.path.exists():
            shutil.copy2(old_review.path,old_review.path.with_name("flag_review-before-manual-"+secrets.token_hex(5)+".json"))
        _write_json_atomic(old_review.path,dict(old_review.payload,identity=identity,version=old_review.payload["version"]+1,dirty=False))
        saved=s["stage_dir"]/"file_review.json"
        if saved.exists():
            saved.rename(saved.with_name("file_review-before-manual-"+secrets.token_hex(5)+".json"))
        # Preserve the previous file choices as an unsaved draft, but do not
        # permit approval on the old evidence. Defer the newly disputed file.
        choices={f["Source File"]:{"accept":bool(f["Accept Update?"]) and f["Source File"]!=source_file,"note":f.get("Owner Note","")} for f in p["files"]}
        _write_json_atomic(s["stage_dir"]/"web_draft.json",{"run":run,"baseline":p["baseline"],"version":p["draft_version"]+1,"dirty":True,"choices":choices})
        _append_log(self.state,{"event":"MANUAL_EXTRACTION_ISSUE_ADDED","at":utc_now(),"run_id":run,"issue_id":issue_id,"source_file":source_file})
        return entry
    def draft_choices(self,body,dirty=True):
        self.idle();p=self.proposal()
        if not p["run"] or body.get("run")!=p["run"]:raise ValueError("Proposal changed")
        if body.get("draft_version",0)!=p["draft_version"]:raise ValueError("Review was edited elsewhere. Reload before editing.")
        choices={}
        for r in body["files"]:
            source=r["Source File"]
            if source in choices or type(r["Accept Update?"]) is not bool:raise ValueError("Invalid or duplicate file choice")
            choices[source]={"accept":r["Accept Update?"],"note":str(r.get("Owner Note",""))}
        if set(choices)!={f["Source File"] for f in p["files"]}:raise ValueError("Missing or unknown file choices")
        payload={"run":p["run"],"baseline":p["baseline"],"version":p["draft_version"]+1,"dirty":dirty,"choices":choices}
        _write_json_atomic(self.state/"staging"/p["run"]/"web_draft.json",payload)
        return {"draft_version":payload["version"],"dirty":dirty}
    def save_choices(self,body):
        self.idle()
        p=self.proposal()
        if body.get("run")!=p["run"] or not p["run"]: raise ValueError("Proposal has changed")
        if body.get("draft_version",0)!=p["draft_version"]:raise ValueError("Review was edited elsewhere. Reload before saving.")
        f=self.root/"choices.csv"
        try:
            with f.open("w",encoding="utf-8",newline="") as h:
                w=csv.DictWriter(h,fieldnames=["Source File","Accept Update?","Owner Note"]); w.writeheader()
                for r in body["files"]:
                    if type(r["Accept Update?"]) is not bool: raise ValueError("Invalid choice")
                    w.writerow({"Source File":r["Source File"],"Accept Update?":str(r["Accept Update?"]).upper(),"Owner Note":str(r.get("Owner Note",""))})
            result=save_file_review(self.state,p["run"],f)
            self.draft_choices(body,dirty=False)
            return result
        finally: f.unlink(missing_ok=True)
    def discard_draft(self,body,*,require_versions=False):
        self.idle();p=self.proposal()
        if require_versions:self.require_review_versions(body,p)
        if not p['run'] or body.get('run')!=p['run'] or body.get('draft_version')!=p['draft_version']:
            raise ValueError('Review changed; reload.')
        if body.get('confirm') is not True:raise ValueError('Confirm discarding the current unsaved choices.')
        path=self.state/'staging'/p['run']/'web_draft.json'
        old=read_json(path,{})
        if old:
            archive=path.parent/('web_draft-discarded-'+secrets.token_hex(6)+'.json')
            _write_json_atomic(archive,old)
            old['dirty']=False;old['version']=p['draft_version']+1;_write_json_atomic(path,old)
            _append_log(self.state,{'event':'DRAFT_DISCARDED','run_id':p['run'],'at':utc_now()})
        return {'discarded':True}
    def draft_history(self):
        self.idle();out=[]
        for path in sorted((self.state/'staging').glob('*/web_draft*.json'),reverse=True):
            payload=read_json(path,{})
            out.append({'run':path.parent.name,'file':path.name,'dirty':payload.get('dirty',False),'version':payload.get('version',0),'choices':payload.get('choices',{})})
        return out[:100]
    def file_details(self,run,source,page=0):
        p=self.proposal()
        if run!=p['run'] or source not in {f['Source File'] for f in p['files']}:raise ValueError('Unknown or replaced file proposal')
        stage=load_latest_stage(self.state)
        old=[] if stage["summary"].get("mode")=="NEW_SEARCH" else self.approved()["records"]
        before,_=_index_records([r for r in old if r.get('Source File')==source],'approved')
        after,_=_index_records([r for r in stage['records'] if r.get('Source File')==source],'staged')
        changed=[]
        for key in sorted(set(before)|set(after)):
            a,b=before.get(key),after.get(key)
            if a is not None and b is not None and _canonical_record(a)==_canonical_record(b):continue
            kind='ADDED' if a is None else 'REMOVED' if b is None else 'MODIFIED'
            changed.append({'identity':key,'type':kind,'before':a,'after':b,'fields':[k for k in sorted(set(a or {})|set(b or {})) if (a or {}).get(k)!=(b or {}).get(k)]})
        return {'count':len(changed),'rows':changed[page*50:(page+1)*50]}
    def decide_proposal(self,body,*,require_versions=False):
        self.idle();self.require_clean_review();p=self.proposal()
        if require_versions:self.require_review_versions(body,p)
        if not p['run'] or body.get('run')!=p['run']:raise ValueError('Proposal changed')
        decision=body.get('decision');note=str(body.get('note',''))
        if decision=='HOLD':return hold_stage(self.state,p['run'],note=note)
        if decision=='REJECT':return reject_stage(self.state,p['run'],note=note)
        raise ValueError('Unknown proposal decision')
    def require_review_versions(self,body,proposal):
        if not proposal.get("run") or body.get("run")!=proposal["run"] or any(type(body.get(k)) is not int or body[k]!=proposal[k] for k in ("draft_version","flag_version")):
            raise ValueError("Displayed review version changed; reload and confirm the current saved choices.")
    def approve(self,body,*,require_versions=False):
        self.idle(); self.require_supported_scan_scope(); p=self.proposal()
        if self.settings.get("requires_rescan"): raise ValueError("Configuration or source state changed; rescan before approval.")
        if self.settings.get("data_dir"):self.source()
        if not p["run"] or body.get("run")!=p["run"]: raise ValueError("Proposal changed")
        fresh=p["summary"].get("mode")=="NEW_SEARCH"
        if self.approved().get("run_id") and fresh!=(self.settings.get("workflow_mode")=="new"):
            raise ValueError("Search mode changed; stage a new proposal before approval.")
        if require_versions:self.require_review_versions(body,p)
        if not p["saved"]:raise ValueError("Save all file choices before approval.")
        if p["flag_dirty"]:raise ValueError("Save flag decisions before approval.")
        # The review is an observation of source bytes, not a lock on external files.
        # Recheck content at the promotion boundary, including same-metadata edits.
        if self.settings.get("data_dir"):
            from nmdc_profiler.update_engine import fingerprint_paths
            manifest=load_latest_stage(self.state)["manifest"]
            try:
                current=unchanged.inputs(self.source(),self.config,unchanged.build_identity(),self.additional_source_roots())
                expected_scope=manifest.get("active_source_roots",{"":manifest.get("data_dir")})
                if expected_scope!=current["source_roots"]:raise ValueError("Source scope changed")
                expected={r["relative_path"]:[r["sha256"],r["size"]] for r in manifest["files"]}
                if expected!={k:v[:2] for k,v in current["source"].items()}:raise ValueError("Source changed")
                fingerprint=manifest.get("config_fingerprint")
                parser_cfg=self.config/"parser_profiles.json"
                config_paths=[self.config/"classification_rules.csv",self.config/"project_identity_overrides.csv"]+([parser_cfg] if parser_cfg.is_file() else [])
                if fingerprint and fingerprint!=fingerprint_paths([]) and fingerprint!=fingerprint_paths(config_paths):
                    raise ValueError("Configuration changed")
                stage_hashes_path=self.state/"staging"/p["run"]/"stage_config_hashes.json"
                if stage_hashes_path.exists():
                    staged_hashes=read_json(stage_hashes_path,None)
                    if not isinstance(staged_hashes,dict) or staged_hashes!=current["config"]:
                        raise ValueError("Configuration changed")
            except (OSError,ValueError,KeyError,TypeError) as exc:
                self.settings["requires_rescan"]=True;self.save_settings()
                raise ValueError("Source or configuration changed; rescan before approval.") from exc
        # Conservative candidate: no override and no unresolved non-routine flag approval.
        routine={"SOURCE_NEW","SOURCE_CHANGED","PARSER_VERSION_CHANGED","CONFIG_CHANGED","CACHE_MISSING","SOURCE_REMOVED"}
        choices=validated_review(self.state,p["run"],required=True).get("choices",{})
        for item in p["files"]:
            choice=choices[item["Source File"]]
            if item["Change Type"]=="REMOVED" and choice["accept"] and not choice["note"].strip():
                raise ValueError("A document removal requires explicit confirmation and a reason.")
        for f in p["flags"]:
            if f["Flag Code"] not in routine or f.get("User Decision") in ("HOLD FOR REVIEW","NEEDS SOURCE CORRECTION","NEEDS PARSER/MAPPING FIX"):
                source=f.get("Source File","")
                # Only source-scoped non-routine evidence can be deferred.
                # Core non-overridable conflict checks remain unchanged.
                if not source or source not in choices or choices[source]["accept"] or not choices[source]["note"].strip():
                    raise ValueError("Unresolved flags require correction or explicitly documented deferral of the affected file; no override.")
        # Classifications are part of the approval boundary, not a mutable export overlay.
        stage=load_latest_stage(self.state)
        stage_dir=stage["stage_dir"]
        pinned=classification_studio.load_studio(stage_dir)
        if pinned!=self.classification_studio_config():
            raise ValueError("Classification configuration changed; restage before approval.")
        review=validated_review(self.state,p["run"],required=True)
        derived_path=stage_dir/"custom_fields.json"
        derived=read_json(derived_path,None) if derived_path.is_file() else None
        if derived is not None and derived!=self.custom_fields():
            raise ValueError("Derived field configuration changed; restage before approval.")
        if not fresh and (pinned!=self.approved_studio_config() or (derived is not None and derived!=self.approved_custom_fields())) and any(not c["accept"] for c in review.get("choices",{}).values()):
            raise ValueError("Classification configuration changed with deferred contributions; resolve or retain the previous configuration before approval.")
        if pinned.get("fields") or fresh:
            _,_,merged=merge_deferred_files(self.state,stage_dir,review)
            if fresh and not merged:
                raise ValueError("The new index contains no accepted records. Check the file selection before replacing the approved index.")
        if pinned.get("fields"):
            docs=build_document_rows(merged)
            _,summaries=classification_studio.enrich_documents(docs,pinned)
            blockers=sum(x["blocking_count"] for x in summaries)
            if blockers:
                raise ValueError(f"{blockers} unresolved classification decision(s); correct the classifications and restage before approval.")
        self.backup("Before approval")
        result=approve_stage(self.state,p["run"],require_file_review=True,allow_conflicts=False,review_removals=True)
        if self.settings.get("workflow_mode")=="new":
            self.settings["workflow_mode"]="update"
            self.settings.pop("new_search_previous_sources",None)
            self.settings.pop("previous_exclusions",None)
            self.save_settings()
        self.invalidate()
        try:self.prepare_views()
        except (ValueError,OSError,MemoryError) as error:
            result["index_warning"]="Approved snapshot saved; derived view preparation failed: "+str(error)
        if self.settings.get("data_dir"):
            try:result["verified_unchanged_eligible"]=unchanged.certify(self.state,self.source(),self.config,unchanged.build_identity(),self.additional_source_roots())
            except (OSError,ValueError,KeyError,TypeError):result["verified_unchanged_eligible"]=False
        return result

    def backup(self,reason):
        self.idle()
        return create_bundle(self.root,reason)
    def restore_copy(self,body=None):
        self.idle()
        value=pick_path(body,"Select verified NMDC recovery ZIP",archive=True,allow_tk=not self.native_host)
        if not value:return {"status":"cancelled"}
        target=self.root.parent/(self.root.name+"-restored-"+secrets.token_hex(5))
        if self.settings.get("data_dir") and target.is_relative_to(self.source()):raise ValueError("Recovery destination overlaps DATA")
        return restore_to_new_workspace(value,target)
    def preview_legacy(self,body=None):
        self.idle()
        value=pick_path(body,"Select legacy package for read-only migration preview",allow_tk=not self.native_host)
        if not value:return {"cancelled":True}
        self.legacy_preview=preview_package(value)
        self.legacy_source_override=None
        return self.legacy_preview
    def select_migration_source(self,body=None):
        self.idle()
        preview=getattr(self,"legacy_preview",None)
        if not preview:raise ValueError("Preview a legacy package before remapping its DATA folder.")
        if isinstance(body,dict) and body.get("clear"):
            self.legacy_source_override=None
            return {"source_root":"","cleared":True}
        value=pick_path(body,"Select moved NMDC DATA folder for migrated workspace",allow_tk=not self.native_host)
        if not value:return {"cancelled":True,"source_root":str(getattr(self,"legacy_source_override","") or "")}
        selected=Path(value).resolve(strict=True)
        if not selected.is_dir():raise ValueError("Selected source root is not a folder.")
        if selected==self.root or selected in self.root.parents or self.root in selected.parents:
            raise ValueError("Selected migration source overlaps active workspace.")
        self.legacy_source_override=str(selected)
        return {"source_root":self.legacy_source_override}
    def migrate_legacy(self,body):
        self.idle()
        preview=getattr(self,"legacy_preview",None)
        if body.get("confirm")!="MIGRATE" or not preview or body.get("preview_sha256")!=preview["preview_sha256"]:
            raise ValueError("Preview the legacy package and type MIGRATE to confirm this exact inventory.")
        if preview["blockers"]:raise ValueError("Resolve migration compatibility blockers before import.")
        source_override=getattr(self,"legacy_source_override",None)
        requested_source=body.get("source_root") or None
        if requested_source is not None and not isinstance(requested_source,str):
            raise ValueError("Invalid remapped DATA folder.")
        if requested_source!=source_override:
            raise ValueError("Remapped DATA folder does not match the selected migration source.")
        self.backup("Before side-by-side migration")
        target=self.root.parent/(self.root.name+"-migrated-"+secrets.token_hex(5))
        if self.settings.get("data_dir") and (target==self.source() or self.source() in target.parents):raise ValueError("Migration destination overlaps DATA")
        result=import_package(preview["package"],target,preview["preview_sha256"],source_root=source_override)
        self.legacy_source_override=None
        return result
    def reset(self,body):
        self.idle()
        if body.get("confirm")!="RESET":raise ValueError("Type RESET to confirm clearing active runtime views.")
        self.settings["requires_rescan"]=True;self.save_settings()
        result=reset_workspace(self.root,"RESET");self.invalidate()
        (self.state/"verified-unchanged.json").unlink(missing_ok=True)
        return result
    def restore_snapshot(self,body):
        self.idle();self.require_clean_review()
        if self.proposal().get("run"):raise ValueError("Resolve or reject the active proposal before restoring a snapshot.")
        result=restore_approved_version(self.root,body.get("run_id",""),body.get("confirm"))
        self.settings["requires_rescan"]=True;self.settings["workflow_mode"]="update";self.save_settings()
        self.invalidate()
        (self.state/"verified-unchanged.json").unlink(missing_ok=True)
        return result
    def undo(self,body):
        self.idle();self.require_clean_review()
        result=undo_approval(self.state,body.get("confirm"))
        self.settings["requires_rescan"]=True;self.save_settings();self.invalidate()
        (self.state/"verified-unchanged.json").unlink(missing_ok=True)
        return result
    def manifest_files(self):
        self.idle()
        s=load_latest_stage(self.state)
        manifest=s.get("manifest") or self.approved().get("manifest",{})
        excluded=read_source_exclusions(self.config/"source_exclusions.csv")
        return [dict(r,owner_excluded=str(r.get("relative_path","")).replace("\\","/").lstrip("/").casefold() in excluded) for r in manifest.get("files",[])]
    def source_choice(self,body):
        self.idle();self.require_clean_review()
        if "choices" in body:
            self.require_supported_scan_scope()
            allowed={r["relative_path"] for r in self.discover_files()["files"] if r["status"] in ("READY","OWNER_EXCLUDED")}
            choices=body["choices"]
            if not isinstance(choices,list) or len(choices)>len(allowed):raise ValueError("Invalid source selection")
            seen=set()
            for choice in choices:
                if not isinstance(choice,dict) or choice.get("source") not in allowed or choice["source"] in seen or type(choice.get("include")) is not bool:
                    raise ValueError("Unknown, duplicate or unavailable source selection")
                seen.add(choice["source"])
            if not choices:return {"decision":"NO_CHANGES"}
            target=self.config/"source_exclusions.csv"
            if target.exists():
                history=self.root/"config-history";history.mkdir(exist_ok=True)
                shutil.copy2(target,history/("source_exclusions-"+secrets.token_hex(8)+".csv"))
            tmp=self.root/("source-choices-"+secrets.token_hex(8)+".csv")
            self.settings["requires_rescan"]=True;self.save_settings()
            try:
                with tmp.open("x",encoding="utf-8",newline="") as h:
                    writer=csv.DictWriter(h,fieldnames=["Source File","Include in Index?","Owner Note"]);writer.writeheader()
                    for choice in choices:writer.writerow({"Source File":choice["source"],"Include in Index?":choice["include"],"Owner Note":str(choice.get("note",""))})
                return set_source_selections_from_file(self.config,tmp)
            finally:tmp.unlink(missing_ok=True)
        rel=body.get("source","")
        if rel not in {r["relative_path"] for r in self.manifest_files()}: raise ValueError("Source not in current inventory")
        if type(body.get("include")) is not bool:raise ValueError("Invalid scope choice")
        self.settings["requires_rescan"]=True;self.save_settings()
        target=self.config/"source_exclusions.csv"
        if target.exists():
            history=self.root/"config-history";history.mkdir(exist_ok=True)
            shutil.copy2(target,history/("source_exclusions-"+secrets.token_hex(8)+".csv"))
        result=set_source_selection(self.config,rel,include=body["include"],reason=str(body.get("note","")))
        return result
    def custom_fields(self):
        return custom_fields.validate(read_json(self.config/"custom_fields.json",{"fields":[],"mappings":[]}),list(OUTPUT_FIELDS)+[k for fields in CORE.values() for k in fields])
    def approved_custom_fields(self):
        run=self.approved().get("run_id","")
        path=self.state/"approved"/"versions"/run/"custom_fields.json"
        # Preserve V1/legacy presentation behavior for snapshots with no V2 pin.
        if not run or not path.is_file():return self.custom_fields()
        return custom_fields.validate(read_json(path,{}),list(OUTPUT_FIELDS)+[k for fields in CORE.values() for k in fields])
    def validate_group_columns(self,config):
        reserved = list(OUTPUT_FIELDS)+list(excel_multisheet.INDEX_BASE_FIELDS)+[k for fields in CORE.values() for k in fields]
        reserved.extend(f.get("heading") or f.get("name","") for f in self.classification_studio_config()["fields"])
        return custom_fields.validate(config,reserved)

    def grouping_preview(self,body):
        self.idle()
        config = self.validate_group_columns(body["config"])
        name = body["name"]
        if name not in [f["Field Name"] for f in config["fields"]]:
            raise ValueError("Choose a grouping column.")
        rows = self.studio_preview_documents()
        classification_studio.enrich_documents(rows,self.classification_studio_config())
        custom_fields.enrich(rows,config)
        counts = Counter(r[name] for r in rows if r[name])
        samples = []
        for row in rows:
            if row[name] and len(samples)<6:
                samples.append([row.get("Document No.",""),row.get("Document Title",""),row[name]])
        return {"total":len(rows),"matched":sum(counts.values()),"groups":counts.most_common(12),"samples":samples}

    def save_custom_fields(self,body):
        self.idle();self.require_clean_review()
        payload=self.validate_group_columns(body)
        path=self.config/"custom_fields.json"
        if path.exists():
            history=self.root/"config-history";history.mkdir(exist_ok=True)
            shutil.copy2(path,history/("custom_fields-"+secrets.token_hex(8)+".json"))
        _write_json_atomic(path,payload)
        run=self.approved().get("run_id","")
        if run and (self.state/"approved"/"versions"/run/"custom_fields.json").is_file():
            self.settings["requires_rescan"]=True;self.save_settings()
        self.invalidate()
        _append_log(self.state,{"event":"CUSTOM_FIELDS_SAVED","at":utc_now(),"fields":len(payload["fields"]),"mappings":len(payload["mappings"])})
        return payload
    def project_mappings(self):
        self.idle();p=self.config/"project_identity_overrides.csv"
        with p.open(encoding="utf-8-sig",newline="") as h:
            r=csv.DictReader(h);return {"columns":r.fieldnames,"rows":list(r)}
    def save_project_mappings(self,body):
        self.idle();self.require_clean_review();current=self.project_mappings();columns=current["columns"];rows=body.get("rows")
        if body.get("columns")!=columns or not isinstance(rows,list) or len(rows)>5000:raise ValueError("Project mapping schema mismatch")
        seen=set()
        for r in rows:
            if not isinstance(r,dict) or set(r)!=set(columns) or not all(isinstance(v,str) for v in r.values()):raise ValueError("Invalid project mapping row")
            source=r.get("Source File","").strip();status=r.get("Decision Status","").strip().upper()
            if not source or source in seen or not r.get("Approved Project No.","").strip() and status=="APPROVED":raise ValueError("Duplicate, missing or incomplete approved project mapping")
            seen.add(source)
        target=self.config/"project_identity_overrides.csv";tmp=target.with_suffix(".tmp")
        try:
            with tmp.open("w",encoding="utf-8-sig",newline="") as h:
                w=csv.DictWriter(h,fieldnames=columns);w.writeheader();w.writerows(rows)
            from nmdc_profiler.project_identity import load_project_identity_overrides
            load_project_identity_overrides(tmp)
            history=self.root/"config-history";history.mkdir(exist_ok=True)
            shutil.copy2(target,history/("project_identity-"+secrets.token_hex(8)+".csv"))
            self.settings["requires_rescan"]=True;self.save_settings();os.replace(tmp,target)
        finally:tmp.unlink(missing_ok=True)
        return {"saved":len(rows),"requires_rescan":True}
    def rules(self):
        self.idle()
        p=self.config/"classification_rules.csv"
        with p.open(encoding="utf-8-sig",newline="") as h:
            r=csv.DictReader(h)
            return {"columns":r.fieldnames,"rows":list(r)}
    def validate_rules_file(self,path):
        with path.open(encoding="utf-8-sig",newline="") as handle:
            reader=csv.DictReader(handle);rows=list(reader)
            if reader.fieldnames!=self.rules()["columns"]:raise ValueError("Rule schema mismatch")
        ids=set()
        for row in rows:
            if None in row or None in row.values():raise ValueError("Invalid rule row")
            key=row["Rule_ID"].strip()
            if not key or key in ids:raise ValueError("Missing or duplicate rule identity")
            ids.add(key)
            if any(row[k].strip().upper() not in ("YES","NO") for k in ("Enabled","Stop_On_Match","Include")):
                raise ValueError("Rule switches must be YES or NO")
        rules=load_rules(path)
        for r in rules:
            if not r.rule_id or not r.words.strip() or r.match_type not in {"EXACT","CONTAINS","STARTS_WITH","ENDS_WITH","FUZZY","REGEX"} or r.scope not in {"FILE","WORKSHEET","SECTION","HEADER","DOC_NUMBER","TITLE"} or r.family not in {"ANY","METHODS","TECH"} or r.include not in {"YES","NO"} or not 0<=r.min_confidence<=100:raise ValueError("Invalid classification rule: "+r.rule_id)
        return rules
    def configuration_history(self):
        self.idle();history=self.root/"config-history"
        types={"classification_rules":"csv","project_identity":"csv","source_exclusions":"csv","custom_fields":"json"}
        versions=[]
        for kind,ext in types.items():
            for path in history.glob(kind+"-*."+ext):
                if path.is_file() and not path.is_symlink():versions.append({"id":path.name,"kind":kind,"modified":path.stat().st_mtime,"sha256":hashlib.sha256(path.read_bytes()).hexdigest()})
        return sorted(versions,key=lambda r:r["modified"],reverse=True)
    def restore_configuration(self,body):
        self.idle();self.require_clean_review()
        if body.get("confirm") is not True:raise ValueError("Confirm configuration restoration")
        record=next((r for r in self.configuration_history() if r["id"]==body.get("id")),None)
        if not record:raise ValueError("Unknown configuration history version")
        kind=record["kind"];name={"classification_rules":"classification_rules.csv","project_identity":"project_identity_overrides.csv","source_exclusions":"source_exclusions.csv","custom_fields":"custom_fields.json"}[kind]
        history=self.root/"config-history";source=history/record["id"];target=self.config/name
        raw=source.read_bytes()
        if hashlib.sha256(raw).hexdigest()!=record["sha256"]:raise ValueError("Configuration history changed")
        tmp=target.with_name(target.name+".restore-"+secrets.token_hex(6))
        try:
            tmp.write_bytes(raw)
            if kind=="classification_rules":self.validate_rules_file(tmp)
            elif kind=="project_identity":
                from nmdc_profiler.project_identity import load_project_identity_overrides
                load_project_identity_overrides(tmp)
            elif kind=="source_exclusions":read_source_exclusions(tmp)
            else:self.validate_group_columns(read_json(tmp,{}))
            if target.exists():shutil.copy2(target,history/(kind+"-"+secrets.token_hex(8)+target.suffix))
            run = self.approved()["run_id"]
            if kind!="custom_fields" or (run and (self.state/"approved"/"versions"/run/"custom_fields.json").is_file()):
                self.settings["requires_rescan"]=True
                self.save_settings()
            os.replace(tmp,target);self.invalidate()
            _append_log(self.state,{"event":"CONFIGURATION_RESTORED","at":utc_now(),"kind":kind,"version":record["id"]})
        finally:tmp.unlink(missing_ok=True)
        return {"restored":record["id"],"requires_rescan":bool(self.settings.get("requires_rescan"))}
    def save_rules(self,body):
        self.idle();self.require_clean_review(); current=self.rules();columns=current["columns"]
        if body.get("columns")!=columns or not isinstance(body.get("rows"),list):raise ValueError("Rule schema mismatch")
        rows=body["rows"]
        if len(rows)>5000 or any(not isinstance(r,dict) or set(r)!=set(columns) or not all(isinstance(v,str) for v in r.values()) for r in rows):raise ValueError("Invalid rule rows")
        target=self.config/"classification_rules.csv";tmp=target.with_suffix(".tmp")
        try:
            with tmp.open("w",encoding="utf-8-sig",newline="") as h:
                w=csv.DictWriter(h,fieldnames=columns);w.writeheader();w.writerows(rows)
            self.validate_rules_file(tmp)
            history=self.root/"config-history";history.mkdir(exist_ok=True)
            shutil.copy2(target,history/("classification_rules-"+secrets.token_hex(8)+".csv"))
            self.settings["requires_rescan"]=True;self.save_settings()
            os.replace(tmp,target)
        finally:tmp.unlink(missing_ok=True)
        self.settings["requires_rescan"]=True;self.save_settings()
        return {"saved":len(rows),"requires_rescan":True}
    def flag_review(self,body):
        self.idle();p=self.proposal()
        if not p["run"] or p["run"]!=body.get("run"):raise ValueError("Proposal changed")
        stage=self._flag_stage(load_latest_stage(self.state))
        return FlagReview(stage,self._flag_rows(stage),p["baseline"])
    def edit_flags(self,body,save):
        review=self.flag_review(body)
        result=review.edit(body,save)
        if save:_append_log(self.state,{"event":"WEB_FLAG_DECISIONS_SAVED","at":utc_now(),"run_id":body["run"],"flag_version":result["flag_version"]})
        return result
    def report_directory(self,parent=None):
        parent=Path(parent or self.settings.get("report_parent") or self.root.parent/"NMDC_V2_Reports").resolve()
        def overlap(a,b):return a==b or a in b.parents or b in a.parents
        sources=[Path(r["path"]).resolve() for r in self.list_source_roots() if r.get("path")]
        sources.extend(Path(p).resolve() for p in self.approved().get("manifest",{}).get("source_roots",{}).values())
        for name in ("PARSER_FIX_REPORTS","SUPPORT_REPORTS"):
            root=(parent/name).resolve()
            if overlap(root,self.root.resolve()):
                raise ValueError("Report path overlaps application workspace")
            for source in sources:
                project=source.parent if source.name.casefold()=="data" else source
                if overlap(root,project):
                    raise ValueError("Select a report folder outside all source folders and their project roots.")
        return parent
    def select_report_directory(self,body=None):
        self.idle()
        value=pick_path(body,"Select report parent outside project and workspace",allow_tk=not self.native_host)
        if value:
            self.settings["report_parent"]=str(self.report_directory(value));self.save_settings()
        return self.settings
    def report_flags(self,body):
        review=self.flag_review(body);result=review.report(body,self.report_directory(),self.state)
        _append_log(self.state,{"event":"PARSER_REPORT_CREATED","at":utc_now(),"run_id":body["run"],"request_sequence":result["request_sequence"]})
        return result

    def profile(self,body):
        scope=body.get("scope");name=str(body.get("name","")).strip()
        if not name or len(name)>100 or scope not in CORE:raise ValueError("Invalid profile")
        fields=self.view_fields(scope)
        cols=body.get("columns")
        if not isinstance(cols,list) or not all(isinstance(x,str) and x in fields for x in cols):raise ValueError("Invalid profile columns")
        profiles=self.settings.setdefault("export_profiles",{})
        profiles[name]={"scope":scope,"columns":list(dict.fromkeys(cols+CORE[scope]))}
        self.save_settings();return profiles
    def multisheet_datasets(self, q="", column="", sort="", desc=False, filters=None):
        events=self.view("events")
        fields=self.view_fields("events",events)
        filtered=apply_filters(filter_rows(events,q,column,sort,desc),filters or {},fields)
        studio_cfg=self.approved_studio_config()
        cf_cfg=self.approved_custom_fields()
        dyn_headings=[f.get("heading") or f.get("name","") for f in sorted(studio_cfg.get("fields",[]),key=lambda f:int(f.get("position",100))) if f.get("enabled",True) and f.get("include_excel",True) and (f.get("heading") or f.get("name"))]
        custom_names=[f.get("Field Name","") for f in cf_cfg.get("fields",[]) if f.get("Enabled?",True) and f.get("Field Name")]
        dyn=list(dict.fromkeys(dyn_headings+custom_names))
        datasets=excel_multisheet.normalize_multisheet_datasets(filtered,dynamic_fields=dyn)
        if cf_cfg.get("fields") or studio_cfg.get("fields"):
            # Reuse the approved document evaluation, including validated manual
            # decisions, rather than evaluating against a differently shaped export row.
            approved_values={str(r.get("Global Document Key") or r.get("Global_Document_Key")):r for r in self.view("documents")}
            for row in datasets["index_rows"]:
                source=approved_values.get(str(row.get("Global_Document_Key")), {})
                for heading in dyn:
                    row[heading]=source.get(heading,"")
        return datasets
    def multisheet_schema(self,datasets,request=None,*,allow_stale=False):
        required={"index_fields":excel_multisheet.INDEX_BASE_FIELDS,
                  "revision_fields":excel_multisheet.REVISION_BASE_FIELDS,
                  "transaction_fields":excel_multisheet.TRANSACTION_BASE_FIELDS}
        available={k:list(datasets[k]) for k in required}
        if request is None:request=available
        if not isinstance(request,dict) or set(request)!=set(required):raise ValueError("Invalid multi-sheet column selection")
        selected={};new_fields={};missing_fields={}
        for k,mandatory in required.items():
            cols=request[k]
            if not isinstance(cols,list) or not all(isinstance(x,str) for x in cols) or len(cols)!=len(set(cols)):raise ValueError("Duplicate or invalid export column")
            missing_fields[k]=[x for x in cols if x not in available[k]]
            if missing_fields[k] and not allow_stale:raise ValueError("Export profile contains unavailable columns")
            if not set(mandatory)<=set(cols):raise ValueError("Mandatory identity, history or provenance column cannot be removed")
            selected[k]=[x for x in cols if x in available[k]]
            new_fields[k]=[x for x in available[k] if x not in cols]
        return selected,available,required,new_fields,missing_fields
    def multisheet_profile(self,body):
        self.idle()
        name=str(body.get("name","")).strip()
        if not name or len(name)>100:raise ValueError("Invalid export profile name")
        selected,_,_,_,_=self.multisheet_schema(self.multisheet_datasets(),body.get("columns"))
        profiles=self.settings.setdefault("multisheet_profiles",{})
        if name not in profiles and len(profiles)>=100:raise ValueError("Maximum export profile count reached")
        profiles[name]={"columns":selected,"explorer":body.get("explorer") is True}
        self.settings["last_multisheet_profile"]=name
        self.save_settings();return profiles[name]
    def _multisheet_request(self,query):
        filters=json.loads(query.get("filters","{}")) if isinstance(query.get("filters"),str) else (query.get("filters") or {})
        datasets=self.multisheet_datasets(query.get("q",""),query.get("column",""),query.get("sort",""),query.get("desc")=="1",filters)
        request=json.loads(query["columns"]) if isinstance(query.get("columns"),str) else query.get("columns")
        profile=query.get("profile","")
        if profile and request is None:
            saved=self.settings.get("multisheet_profiles",{}).get(profile)
            if not saved:raise ValueError("Unknown multi-sheet profile")
            request=saved["columns"]
        schema,available,required,new,missing=self.multisheet_schema(datasets,request,allow_stale=bool(profile and not query.get("columns")))
        datasets.update(schema)
        return datasets,available,required,new,missing
    def multisheet_plan(self, query):
        datasets,available,required,new,missing=self._multisheet_request(query)
        preflight=excel_multisheet.capacity_preflight(datasets,target_fn=excel_target)
        token=preview_token(self,dict(query,mode="multisheet"),{k:datasets[k] for k in required})
        return {
            "run":self.approved()["run_id"],
            "preview":token,
            "include_explorer":query.get("explorer")=="1",
            "index_rows":len(datasets["index_rows"]),
            "revision_rows":len(datasets["revision_rows"]),
            "transaction_rows":len(datasets["transaction_rows"]),
            "index_fields":datasets["index_fields"],
            "revision_fields":datasets["revision_fields"],
            "transaction_fields":datasets["transaction_fields"],
            "ambiguity_flags":datasets["ambiguity_flags"],
            "available_columns":available,"mandatory_columns":required,"unselected_columns":new,"missing_profile_columns":missing,
            "sample":{k:[{col:r.get(col,"") for col in datasets[k.replace("_rows","_fields")]} for r in datasets[k][:5]] for k in ("index_rows","revision_rows","transaction_rows")},
            "preflight":preflight,
            "links":link_summary(datasets["transaction_rows"],datasets["transaction_fields"]),
            "exceptions":link_exceptions(datasets["transaction_rows"],datasets["transaction_fields"],excel_target),
            "date_exceptions":date_exceptions(datasets["transaction_rows"],datasets["transaction_fields"]),
        }
    def multisheet_export(self, query):
        datasets,_,required,_,_=self._multisheet_request(query)
        expected=preview_token(self,dict(query,mode="multisheet"),{k:datasets[k] for k in required})
        if not hmac.compare_digest(query.get("preview",""),expected):
            raise ValueError("Export preview changed; preview the current snapshot, configuration and filters again.")
        preflight=excel_multisheet.capacity_preflight(datasets,target_fn=excel_target)
        include_explorer=query.get("explorer")=="1"
        if preflight["blocked"]:
            raise ValueError(" ".join(preflight["reasons"]))
        if not preflight["fits_single_workbook"]:
            if query.get("partition")!="confirmed" or query.get("run")!=self.approved()["run_id"]:
                raise ValueError("Confirm partitioning for the current approved snapshot.")
            data=excel_multisheet.partition_multisheet_export(
                datasets,
                target_fn=excel_target,
                snapshot_id=self.approved()["run_id"],
                include_explorer=include_explorer,
                owner_confirmed=True,
            )
            _append_log(self.state,{"event":"MULTISHEET_EXPORT_PARTITIONED","at":utc_now(),"run_id":self.approved()["run_id"],"rows":len(datasets["transaction_rows"])})
            return data,"application/zip","NMDC_DOCUMENT_INDEX_PARTS.zip"
        data=excel_multisheet.build_multisheet_workbook(
            datasets,
            target_fn=excel_target,
            include_explorer=include_explorer,
        )
        _append_log(self.state,{"event":"MULTISHEET_EXPORT_CREATED","at":utc_now(),"run_id":self.approved()["run_id"],"documents":len(datasets["index_rows"]),"revisions":len(datasets["revision_rows"]),"events":len(datasets["transaction_rows"]),"explorer":include_explorer})
        return data,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet","NMDC_DOCUMENT_INDEX.xlsx"
    def export_protected_roots(self):
        roots=[str(self.root.resolve())]
        roots.extend(str(Path(r["path"]).resolve()) for r in self.list_source_roots() if r.get("path"))
        roots.extend(str(Path(p).resolve()) for p in self.approved().get("manifest",{}).get("source_roots",{}).values())
        if self.settings.get("data_dir"):roots.append(str(Path(self.settings["data_dir"]).resolve()))
        return list(dict.fromkeys(roots))
    def remember_generated_export(self,data,filename):
        digest=hashlib.sha256(data).hexdigest()
        self.pending_exports[digest]={"run_id":self.approved()["run_id"],"filename":filename,"bytes":len(data)}
        while len(self.pending_exports)>20:self.pending_exports.pop(next(iter(self.pending_exports)))
    def register_export_delivery(self,body):
        if not self.native_host:raise ValueError("Native delivery evidence requires the desktop host.")
        p=self._assert_safe_output_target(body.get("path",""))
        if not p.is_file() or p.is_symlink() or p.suffix.lower() not in (".xlsx",".csv",".json",".zip"):
            raise ValueError("Delivered export is not an allowed existing file.")
        h=hashlib.sha256()
        with p.open("rb") as stream:
            for chunk in iter(lambda:stream.read(1024*1024),b""):h.update(chunk)
        digest=h.hexdigest()
        record=self.pending_exports.get(digest)
        if not record:raise ValueError("File bytes do not match a generated export from this session.")
        _append_log(self.state,{"event":"EXPORT_DELIVERED","at":utc_now(),"run_id":record["run_id"],"output_path":str(p),"sha256":digest,"bytes":record["bytes"],"note":"Native host confirmed completed export publication"})
        return {"recorded":True}
    def _assert_safe_output_target(self, target):
        p=Path(target).resolve()
        def overlap(a,b): return a==b or a in b.parents or b in a.parents
        if overlap(p,self.root): raise ValueError("Output workbook cannot be inside the application workspace.")
        for r in self.list_source_roots():
            if r.get("path") and overlap(p,Path(r["path"]).resolve()):
                raise ValueError("Output workbook cannot overwrite or live inside a read-only source folder.")
        for root in self.approved().get("manifest",{}).get("source_roots",{}).values():
            if overlap(p,Path(root).resolve()):raise ValueError("Output cannot overwrite an original approved source folder.")
        if self.settings.get("data_dir") and overlap(p,Path(self.settings["data_dir"]).resolve()):
            raise ValueError("Output workbook cannot overwrite or live inside DATA.")
        return p
    def inspect_workbook(self, body):
        path=body.get("path") or ""
        if not path: raise ValueError("Target workbook path is required.")
        p=self._assert_safe_output_target(path)
        if not body.get("compare"):return excel_updater.inspect_target_workbook(p)
        if not self.approved().get("run_id"):raise ValueError("Approve an index before preparing an Excel update.")
        datasets=self.multisheet_datasets(body.get("q",""),body.get("column",""),body.get("sort",""),bool(body.get("desc")),body.get("filters") or {})
        return excel_updater.preview_workbook_update(p,datasets,target_fn=excel_target,reconcile_policy=body.get("reconcile_policy","keep_approved"),include_explorer=bool(body.get("explorer")))
    def update_existing_workbook(self, body):
        path=body.get("path") or ""
        if not path: raise ValueError("Target workbook path is required.")
        p=self._assert_safe_output_target(path)
        datasets=self.multisheet_datasets(
            body.get("q",""),body.get("column",""),body.get("sort",""),bool(body.get("desc")),body.get("filters") or {}
        )
        self.idle()
        if not self.approved().get("run_id"):raise ValueError("Approve an index before Excel update.")
        if not body.get("preview"):raise ValueError("Inspect and confirm the workbook update preview.")
        result=excel_updater.safe_update_workbook(
            p,
            datasets,
            target_fn=excel_target,
            backup_dir=self.root/"export-backups",
            mode=body.get("mode","update"),
            reconcile_policy=body.get("reconcile_policy","keep_approved"),
            include_explorer=bool(body.get("explorer")),
            expected_preview=body["preview"],
        )
        _append_log(self.state,{
            "event":"WORKBOOK_UPDATED",
            "at":utc_now(),
            "run_id":self.approved()["run_id"],
            "mode":result["mode"],
            "output_path":result["output_path"],
            "backup_path":result["backup_path"],
            "archived_orphans":result["archived_orphans_count"],
            "managed_conflicts":result["managed_conflicts_count"],
        })
        return result
    def history_entries(self, limit=500):
        raw=build_history_rows(self.state)[-limit:]
        log=_read_jsonl(self.state/"logs"/"history.jsonl")[-limit:]
        enriched=[]
        for row,event in zip(raw,log):
            item=dict(row)
            item.setdefault("at", item.get("Date/Time") or item.get("Timestamp") or item.get("Time") or "")
            item.setdefault("operation", item.get("Event") or item.get("event") or "EVENT")
            item.setdefault("ref", item.get("Run ID") or event.get("report_id") or event.get("request_sequence") or "")
            item.setdefault("description", item.get("Note") or item.get("Summary") or item.get("Details") or item.get("operation") or "")
            item.setdefault("status", item.get("Decision") or item.get("Status") or "RECORDED")
            item.setdefault("snapshot_id", item.get("Run ID") or item.get("run_id") or "")
            item.setdefault("historical_export_path", event.get("output_path") or "")
            enriched.append(item)
        return enriched
    def export_history(self,body):
        rows=self.history_entries()
        selected=body.get("indices")
        if not isinstance(selected,list) or not selected or len(selected)>len(rows) or any(
            type(i) is not int or not 0<=i<len(rows) for i in selected
        ) or len(set(selected))!=len(selected):
            raise ValueError("Invalid history selection. Refresh History.")
        fields=["at","operation","ref","description","status","historical_export_path","Note"]
        records=[[str(rows[i].get(k) or "") for k in fields] for i in selected]
        if records!=body.get("displayed"):
            raise ValueError("History changed. Refresh before exporting.")
        out=io.StringIO(newline="")
        writer=csv.writer(out)
        writer.writerow(fields)
        for record in records:
            writer.writerow(["'"+v if v.lstrip().startswith(("=","+","-","@")) else v for v in record])
        data=out.getvalue().encode("utf-8-sig")
        self.remember_generated_export(data,"NMDC_History.csv")
        return data

    def _load_snapshot_records(self, run_id):
        if not re.fullmatch(r"[A-Za-z0-9_-]+", str(run_id or "")):
            raise ValueError("Invalid snapshot run ID")
        p=self.state/"approved"/"versions"/str(run_id)/"records.jsonl"
        if not p.is_file():
            raise ValueError(f"Approved snapshot not found: {run_id}")
        rows=[]
        for line in p.read_text(encoding="utf-8").splitlines():
            if line.strip():
                rows.append(json.loads(line))
        return rows
    def compare_snapshots(self, run_a, run_b):
        rows_a=self._load_snapshot_records(run_a)
        rows_b=self._load_snapshot_records(run_b)
        def by_document(rows):
            groups={}
            for row in rows:
                key=str(row.get("Global_Document_Key") or row.get("Global Document Key") or (str(row.get("Project No.",""))+"|"+str(row.get("Document No.",""))))
                groups.setdefault(key,[]).append(_canonical_record(row))
            return {k:sorted(json.dumps(v,sort_keys=True,ensure_ascii=False,default=str) for v in group) for k,group in groups.items()}
        docs_a=by_document(rows_a)
        docs_b=by_document(rows_b)
        keys_a=set(docs_a); keys_b=set(docs_b)
        added=sorted(keys_b-keys_a)
        removed=sorted(keys_a-keys_b)
        changed=sorted(k for k in (keys_a & keys_b) if docs_a[k]!=docs_b[k])
        # Compare only evidence pinned to each historical snapshot. Legacy
        # versions without a pin cannot be retrospectively inferred from live rules.
        def config_evidence(run):
            folder=self.state/"approved"/"versions"/run
            manifest=read_json(folder/"manifest.json",{})
            result={"parser_version":manifest.get("parser_version") or None,
                    "extraction_configuration":manifest.get("config_fingerprint") or None}
            for key in ("classification_studio","custom_fields"):
                path=folder/(key+".json")
                result[key]=hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else None
            return result
        ca,cb=config_evidence(run_a),config_evidence(run_b)
        configuration={key:{"status":"NOT_PINNED" if ca[key] is None or cb[key] is None else ("UNCHANGED" if ca[key]==cb[key] else "CHANGED"),
                            "a":ca[key],"b":cb[key]} for key in ca}
        return {
            "run_a":run_a,
            "run_b":run_b,
            "configuration":configuration,
            "events_a":len(rows_a),
            "events_b":len(rows_b),
            "events_delta":len(rows_b)-len(rows_a),
            "documents_a":len(keys_a),
            "documents_b":len(keys_b),
            "added_documents":len(added),
            "removed_documents":len(removed),
            "changed_documents":len(changed),
            "sample_added":added[:50],
            "sample_removed":removed[:50],
            "sample_changed":changed[:50],
        }
    def list_backups(self):
        return list_verified_backups(self.root)
    def rebuild_cache(self):
        self.idle()
        cache_dir=self.state/"cache"
        if cache_dir.exists():
            shutil.rmtree(cache_dir)
        self.invalidate()
        rebuilt_events=0
        if (self.state/"approved"/"current.json").is_file():
            self.prepare_views()
            rebuilt_events=len(self.approved()["records"])
        _append_log(self.state,{"event":"CACHE_REBUILT","at":utc_now(),"events":rebuilt_events})
        return {"status":"rebuilt","events":rebuilt_events,"preserved":["approved snapshots","source folders","exports","settings","rules"]}

def server_for(app):
    class Handler(BaseHTTPRequestHandler):
        server_version="NMDC-V2"
        def log_message(self,*args): pass
        def send(self,code,payload,ctype="application/json",name=None):
            if not isinstance(payload,bytes): payload=json.dumps(payload,ensure_ascii=False,default=str).encode()
            self.send_response(code); self.send_header("Content-Type",ctype)
            self.send_header("Content-Length",str(len(payload))); self.send_header("Cache-Control","no-store")
            self.send_header("X-Content-Type-Options","nosniff"); self.send_header("Referrer-Policy","no-referrer")
            self.send_header("Content-Security-Policy","default-src 'self'; script-src 'self'; style-src 'self'; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'")
            if name:self.send_header("Content-Disposition",'attachment; filename="'+name+'"')
            self.end_headers();self.wfile.write(payload);self.wfile.flush()
        def auth(self,api=True):
            expected="127.0.0.1:"+str(self.server.server_port)
            if self.headers.get("Host")!=expected: raise PermissionError("Host rejected")
            origin=self.headers.get("Origin")
            if origin and origin!="http://"+expected: raise PermissionError("Origin rejected")
            if self.command=="POST" and origin!="http://"+expected: raise PermissionError("Origin required")
            if api and not hmac.compare_digest(self.headers.get("Authorization",""),"Bearer "+app.token): raise PermissionError("Invalid session")
        def do_GET(self):
            try:
                u=urlsplit(self.path); path=u.path
                if path in ("/","/app.js","/grid.js","/desktop_bridge.js","/style.css"):
                    self.auth(False); f=WEB/("index.html" if path=="/" else path[1:])
                    return self.send(200,f.read_bytes(),"text/html; charset=utf-8" if path=="/" else "text/css; charset=utf-8" if path.endswith(".css") else "application/javascript; charset=utf-8")
                self.auth()
                q={k:v[0] for k,v in parse_qs(u.query).items()}
                with app.guard:
                    if path=="/api/status":
                        a=app.approved()
                        return self.send(200,{"job":app.job,"settings":app.settings,"approved_run":a["run_id"],"events":len(a["records"]),"package":package_identity()})
                    if path=="/api/review":return self.send(200,app.proposal(include_counts=True))
                    if path=="/api/workflow":return self.send(200,app.workflow_state())
                    if path=="/api/dashboard":return self.send(200,app.dashboard())
                    if path=="/api/export-protection":return self.send(200,{"roots":app.export_protected_roots()})
                    if path=="/api/source-roots":return self.send(200,{"roots":app.list_source_roots()})
                    if path=="/api/discover":return self.send(200,app.discover_files())
                    if path=="/api/coverage":return self.send(200,app.coverage_report())
                    if path=="/api/classification/studio":
                        st=app.classification_studio_config()
                        docs=app.studio_preview_documents()
                        _,evals=classification_studio.enrich_documents(docs,st)
                        return self.send(200,{"studio":st,"summaries":evals,"document_count":len(docs)})
                    if path=="/api/review-details":return self.send(200,app.file_details(q.get("run",""),q.get("source",""),max(0,int(q.get("page","0")))))
                    if path=="/api/draft-history":return self.send(200,app.draft_history())
                    if path=="/api/sources":return self.send(200,app.manifest_files())
                    if path=="/api/rules":return self.send(200,app.rules())
                    if path=="/api/config-history":return self.send(200,app.configuration_history())
                    if path=="/api/custom-fields":return self.send(200,app.custom_fields())
                    if path=="/api/project-mappings":return self.send(200,app.project_mappings())
                    if path=="/api/register":return self.send(200,app.register_page(q))
                    if path=="/api/document-history":
                        return self.send(200,app.document_history(q.get("run",""),q.get("document",""),
                                         q.get("revision",""),q.get("selected",""),int(q.get("page","0"))))
                    if path=="/api/history":return self.send(200,app.history_entries())
                    if path=="/api/history/compare":return self.send(200,app.compare_snapshots(q.get("a",""),q.get("b","")))
                    if path=="/api/backups":return self.send(200,app.list_backups())
                    if path=="/api/support/diagnostics":return self.send(200,ai_support.collect_health_diagnostics(app))
                    if path=="/api/support/reports":return self.send(200,{"reports":ai_support.load_support_register(app),"lifecycle":list(ai_support.LIFECYCLE_STATES),"categories":list(ai_support.ALLOWED_CATEGORIES)})
                    if path=="/api/export-multisheet-plan":return self.send(200,app.multisheet_plan(q))
                    if path=="/api/export-multisheet":
                        data,ctype,fname=app.multisheet_export(q)
                        app.remember_generated_export(data,fname)
                        return self.send(200,data,ctype,fname)
                    if path in ("/api/index","/api/export","/api/export-plan"):
                        scope=q.get("scope","events");filters=json.loads(q.get("filters","{}"))
                        if path=="/api/index":
                            result=app.query_page(scope,q.get("q",""),q.get("column",""),q.get("sort",""),q.get("desc")=="1",filters,max(0,int(q.get("page","0"))),q.get("group",""))
                            return self.send(200,{**result,"run":app.cache["approved"]["run_id"]})
                        rows=app.view(scope); fields=app.view_fields(scope,rows)
                        rows=apply_filters(filter_rows(rows,q.get("q",""),q.get("column",""),q.get("sort",""),q.get("desc")=="1"),filters,fields)
                        selected=q.get("columns","").split("|") if q.get("columns") else fields
                        selected=list(dict.fromkeys(selected+CORE[scope]))
                        if not set(selected)<=set(fields): raise ValueError("Unknown column")
                        fmt=q.get("format","xlsx")
                        if path=="/api/export-plan":
                            parts=partition_plan(rows,selected)
                            return self.send(200,{"rows":len(rows),"parts":len(parts),"run":app.approved()["run_id"],"preview":preview_token(app,q,selected),"links":link_summary(rows,selected),"exceptions":link_exceptions(rows,selected,excel_target),"date_exceptions":date_exceptions(rows,selected),"availability":"Targets have not been checked for availability. Native/formula eligibility verifies syntax only; verify actual clicks on both PCs."})
                        if not hmac.compare_digest(q.get("preview",""),preview_token(app,q,selected)):
                            raise ValueError("Export preview changed; preview the current snapshot, configuration and filters again.")
                        if fmt=="xlsx":
                            warnings=sum(v["literal_unverified"] for v in link_summary(rows,selected).values())
                            if warnings and (q.get("literal_links")!="confirmed" or q.get("run")!=app.approved()["run_id"]):raise ValueError("Some hyperlink targets must remain literal. Review export preview and confirm.")
                            if date_exceptions(rows,selected) and (q.get("literal_dates")!="confirmed" or q.get("run")!=app.approved()["run_id"]):raise ValueError("Some date values precede the Excel date system and must remain literal. Review export preview and confirm.")
                        if fmt=="xlsx" and len(partition_plan(rows,selected))>1:
                            if q.get("partition")!="confirmed" or q.get("run")!=app.approved()["run_id"]:raise ValueError("Confirm partitioning for the current approved snapshot.")
                            data=partition_export(rows,selected);app.remember_generated_export(data,"NMDC_INDEX_PARTS.zip")
                            return self.send(200,data,"application/zip","NMDC_INDEX_PARTS.zip")
                        data=export_bytes(rows,selected,fmt)
                        app.remember_generated_export(data,"NMDC_DOCUMENT_INDEX."+fmt)
                        return self.send(200,data,{"xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet","csv":"text/csv","json":"application/json"}[fmt],"NMDC_DOCUMENT_INDEX."+fmt)
                    return self.send(404,{"error":"Unknown route"})
            except PermissionError as e:self.send(403,{"error":str(e)})
            except (ValueError,OSError,KeyError) as e:self.send(400,{"error":str(e)})
            except Exception as e:self.send(500,{"error":str(e)})
        def do_POST(self):
            try:
                self.auth()
                size=int(self.headers.get("Content-Length","0"))
                if not 0<=size<=2_000_000: raise ValueError("Request too large")
                if not self.headers.get("Content-Type","").startswith("application/json"):raise ValueError("JSON required")
                body=json.loads(self.rfile.read(size) or b"{}")
                if not isinstance(body,dict):raise ValueError("JSON object required")
                with app.guard:
                    path=urlsplit(self.path).path
                    if path=="/api/select":result=app.select(body)
                    elif path=="/api/source-roots":result=app.mutate_source_roots(body)
                    elif path=="/api/workflow-mode":result=app.set_workflow_mode(body)
                    elif path=="/api/scan":result=app.start(body.get("full") is True)
                    elif path=="/api/cancel":result=app.cancel_job()
                    elif path=="/api/draft":result=app.draft_choices(body)
                    elif path=="/api/discard-draft":result=app.discard_draft(body,require_versions=True)
                    elif path=="/api/proposal-decision":result=app.decide_proposal(body,require_versions=True)
                    elif path=="/api/save-choices":result=app.save_choices(body)
                    elif path=="/api/approve":result=app.approve(body,require_versions=True)
                    elif path=="/api/source-choice":result=app.source_choice(body)
                    elif path=="/api/rules":result=app.save_rules(body)
                    elif path=="/api/config-restore":result=app.restore_configuration(body)
                    elif path=="/api/grouping-preview":result=app.grouping_preview(body)
                    elif path=="/api/grouping-save":
                        if app.custom_fields()!=body["original"]:
                            raise ValueError("Columns changed in another window. Reopen the latest version before saving.")
                        result=app.save_custom_fields(body["config"])
                    elif path=="/api/custom-fields":result=app.save_custom_fields(body)
                    elif path=="/api/classification/studio":result=app.save_classification_studio(body)
                    elif path=="/api/classification/preview":result=app.preview_classification_field(body)
                    elif path=="/api/classification/lists/import":result=app.import_classification_list(body)
                    elif path=="/api/project-mappings":result=app.save_project_mappings(body)
                    elif path=="/api/report":result=app.report_flags(body)
                    elif path=="/api/review/manual-issue":result=app.add_manual_extraction_issue(body)
                    elif path=="/api/flag-draft":result=app.edit_flags(body,False)
                    elif path=="/api/flag-save":result=app.edit_flags(body,True)
                    elif path=="/api/report-directory":result=app.select_report_directory(body)
                    elif path=="/api/profile":result=app.profile(body)
                    elif path=="/api/multisheet-profile":result=app.multisheet_profile(body)
                    elif path=="/api/export-inspect":result=app.inspect_workbook(body)
                    elif path=="/api/export-update":result=app.update_existing_workbook(body)
                    elif path=="/api/index-view":result=app.save_view(body)
                    elif path=="/api/export-history":return self.send(200,app.export_history(body),"text/csv","NMDC_History.csv")
                    elif path=="/api/export-delivered":result=app.register_export_delivery(body)
                    elif path=="/api/backup":result=app.backup("Manual recovery snapshot")
                    elif path=="/api/cache-rebuild":result=app.rebuild_cache()
                    elif path=="/api/support/preview":result=ai_support.preview_support_report(app,body)
                    elif path=="/api/support/install-profile":
                        result=ai_support.apply_profile_update(app,body)
                        _append_log(app.state,{"event":"SUPPORT_PROFILE_INSTALLED","at":utc_now(),"report_id":result["report_id"]})
                    elif path=="/api/support/verify-retry":
                        result=ai_support.verify_support_retry(app,body)
                        _append_log(app.state,{"event":"SUPPORT_RETRY_VERIFIED","at":utc_now(),"report_id":result["report_id"],"run_id":result["retry_evidence"]["run"]})
                    elif path=="/api/support/reports":
                        if not body.get("preview_token"):raise ValueError("Inspect the privacy preview before generating the report.")
                        result=ai_support.create_support_report(app,body)
                        _append_log(app.state,{"event":"SUPPORT_REPORT_CREATED","at":utc_now(),"report_id":result["report_id"],"category":result["category"]})
                    elif path=="/api/support/reports/status":
                        result=ai_support.update_support_status(app,body)
                        _append_log(app.state,{"event":"SUPPORT_REPORT_UPDATED","at":utc_now(),"report_id":result["report_id"],"status":result["status"]})
                    elif path=="/api/support/verify-update":
                        result=ai_support.verify_update_package(body.get("path",""))
                    elif path=="/api/restore-copy":result=app.restore_copy(body)
                    elif path=="/api/undo":result=app.undo(body)
                    elif path=="/api/restore-snapshot":result=app.restore_snapshot(body)
                    elif path=="/api/reset":result=app.reset(body)
                    elif path=="/api/migration-preview":result=app.preview_legacy(body)
                    elif path=="/api/migration-source":result=app.select_migration_source(body)
                    elif path=="/api/migration-import":result=app.migrate_legacy(body)
                    elif path=="/api/backup-policy":
                        keep=body.get("keep")
                        if type(keep) is not int or not 1<=keep<=100:raise ValueError("Backup retention must be an integer from 1 to 100")
                        app.idle();app.settings["backup_retention"]=keep;app.save_settings();result={"keep":keep}
                    elif path=="/api/preferences":
                        if body.get("theme") not in ("light","dark"):raise ValueError("Invalid theme")
                        if "density" in body and body.get("density") not in ("compact","comfortable"):raise ValueError("Invalid density")
                        app.settings["theme"]=body["theme"]
                        if "density" in body:app.settings["density"]=body["density"]
                        app.save_settings();result=app.settings
                    elif path=="/api/exit":
                        app.idle()
                        self.send(200,{"status":"closing"})
                        threading.Thread(target=self.server.shutdown,daemon=True).start()
                        return
                    else:return self.send(404,{"error":"Unknown route"})
                    return self.send(200,result)
            except PermissionError as e:self.send(403,{"error":str(e)})
            except (ValueError,OSError,KeyError) as e:self.send(400,{"error":str(e)})
            except Exception as e:self.send(500,{"error":str(e)})
    s=ThreadingHTTPServer(("127.0.0.1",0),Handler)
    return s

def self_test():
    import tempfile, zipfile, urllib.request
    with tempfile.TemporaryDirectory() as d:
        app=App(Path(d)/"workspace")
        s=server_for(app);t=threading.Thread(target=s.serve_forever,daemon=True);t.start()
        try:
            url="http://127.0.0.1:"+str(s.server_port)
            req=urllib.request.Request(url+"/api/status",headers={"Authorization":"Bearer "+app.token})
            assert json.load(urllib.request.urlopen(req))["events"]==0
            assert b"NMDC" in urllib.request.urlopen(url).read()
            try: urllib.request.urlopen(url+"/api/status")
            except urllib.error.HTTPError as e: assert e.code==403
            else:raise AssertionError("Missing token accepted")
            rows=[{"Event_Key":"E1","Document No.":"0001","Document Title":"=1+1","Document Link":"https://example.invalid/a","Event Date":"2026-11-28","Source File":"test.xlsx"}]
            b=export_bytes(rows,list(rows[0]),"xlsx")
            with zipfile.ZipFile(io.BytesIO(b)) as z:
                assert z.testzip() is None and "xl/tables/table1.xml" in z.namelist()
                assert b'NMDCIndex' in z.read("xl/tables/table1.xml")
                assert b'<f>' not in z.read("xl/worksheets/sheet1.xml")
            assert filter_rows(rows,"0001 -missing","Document No.")==rows
            assert partition_plan(rows*5,list(rows[0]),row_limit=2,link_limit=2)==[(0,2),(2,4),(4,5)]
            # Exercise the pinned production update and review engine with an isolated synthetic processor.
            data=Path(d)/"project"/"DATA";data.mkdir(parents=True);source=data/"register.xlsx";source.write_bytes(b"synthetic input")
            before=hashlib.sha256(source.read_bytes()).hexdigest()
            def processor(path,rel):
                return [{"Event_Key":"E1","Source File":rel,"Project No.":"0001","Document No.":"D1","Document Title":"Fixture","Revision":"A","Revision_Key":"R1","Global_Document_Key":"D1","Source Sheet":"Register","Source Row":2,"Source Cell":"A2","Event Date":"2026-11-28"}]
            staged=stage_update(data_dir=data,state_dir=app.state,processor=processor)
            p=app.proposal();assert p["run"]==staged["run_id"] and len(p["files"])==1
            try:app.approve({"run":p["run"]})
            except ValueError:pass
            else:raise AssertionError("Unsaved approval permitted")
            draft=app.draft_choices({"run":p["run"],"files":p["files"],"draft_version":0})
            assert app.proposal()["draft_dirty"]
            try:app.approve({"run":p["run"]})
            except ValueError:pass
            else:raise AssertionError("Draft approval permitted")
            app.save_choices({"run":p["run"],"files":p["files"],"draft_version":draft["draft_version"]})
            assert app.proposal()["saved"]
            app.approve({"run":p["run"]})
            assert app.approved()["records"][0]["Event_Key"]=="E1"
            assert hashlib.sha256(source.read_bytes()).hexdigest()==before
            assert app.view("events")[0]["Document No."]=="D1"
            for query,column in [('"D1"',"Document No."),("d1 -missing",""),('"D1"',""),("missing","")]:
                page=app.query_page("events",query,column,filters={"Project No.":["0001"]},group="Revision")
                expected=filter_rows(app.view("events"),query,column)
                assert page["rows"]==expected and page["count"]==len(expected)
            assert app.query_page("events",filters={"Project No.":["9999"]})["count"]==0
            assert app.query_page("events",group="Revision")["groups"]==[{"value":"A","count":1}]
            assert app.save_view({"name":"QA","scope":"events","filters":{"Project No.":["0001"]},"columns":["Document No."]})["QA"]["columns"]==["Document No."]
            assert filter_rows(rows,'"0001"',"Document No.")==rows
            assert not filter_rows(rows,'"001"',"Document No.")
            profiles=app.profile({"name":"Test","scope":"events","columns":["Document No."]})
            assert "Event_Key" in profiles["Test"]["columns"] and "Test" in read_json(app.settings_path,{})["export_profiles"]
            assert len(app.manifest_files())==1
            assert app.rules()["columns"]
            # New isolated synthetic proposal with a parser flag, no approval.
            source.write_bytes(b"synthetic input changed")
            result=stage_update(data_dir=data,state_dir=app.state,processor=processor,
                post_process_flags=lambda:[{"level":"REVIEW","code":"UNRECOGNIZED_LAYOUT","source":"register.xlsx","source_sheet":"Register","message":"Synthetic test"}])
            p=app.proposal()
            flag=next(r for r in p["flags"] if r["Flag Code"]=="UNRECOGNIZED_LAYOUT")
            # Explicit isolated reporting location for the synthetic test; no live project root selected.
            report=app.report_flags({"run":p["run"],"flag_version":p["flag_version"],"ids":[flag["Flag ID"]],"comment":"Synthetic expected mapping"})
            assert report["parser_mapping_fix_requests"]==1
            report_dir=Path(d)/"NMDC_V2_Reports"/"PARSER_FIX_REPORTS"/"0001"
            assert (report_dir/"PARSER_FIX_REQUEST.md").exists()
            assert app.approved()["records"][0]["Event_Key"]=="E1"
            # Cancellation cannot replace the previous staged pointer or the approved version.
            marker=app.state/"staging"/"latest.json"; prior=marker.read_bytes()
            def stop(phase,current,total):
                if phase=="Publish proposal":raise ScanCancelled("test")
            try:stage_update(data_dir=data,state_dir=app.state,processor=processor,checkpoint=stop)
            except ScanCancelled:pass
            else:raise AssertionError("Cancellation not respected")
            assert marker.read_bytes()==prior and app.approved()["records"][0]["Event_Key"]=="E1"
            backup=app.backup("Synthetic recovery test")
            recovered=Path(d)/"restored"
            restore_to_new_workspace(backup["path"],recovered)
            assert inventory(recovered)==inventory(app.root)
            try:restore_to_new_workspace(backup["path"],recovered)
            except ValueError:pass
            else:raise AssertionError("Restore overwrote existing folder")
            print("Standalone HTTP/auth/XLSX and production update/review smoke PASS")
        finally:s.shutdown();s.server_close();app.invalidate();app.lock.close()
def main():
    p=argparse.ArgumentParser();p.add_argument("--self-test",action="store_true");p.add_argument("--workspace",type=Path);p.add_argument("--no-browser",action="store_true");p.add_argument("--native-host",action="store_true")
    args=p.parse_args()
    if args.self_test:self_test();return
    root=args.workspace or Path(os.environ.get("LOCALAPPDATA",Path.home()))/"NMDCIndexV2"
    app=App(root,native_host=args.native_host)
    try:
        s=server_for(app);url="http://127.0.0.1:"+str(s.server_port)+"/#"+app.token
        print("NMDC V2 running. Close using Exit in the app. "+url,flush=True)
        if not args.no_browser:webbrowser.open(url)
        s.serve_forever()
    finally:
        if "s" in locals():s.server_close()
        app.invalidate();app.lock.close()
if __name__=="__main__":
    multiprocessing.freeze_support()
    main()
