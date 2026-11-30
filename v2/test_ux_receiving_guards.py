"""Receiving-review safety regressions. Use synthetic workbooks only."""
import hashlib
import tempfile
import unittest
from pathlib import Path

from nmdc_profiler.update_engine import stage_update, _write_json_atomic
from v2.launcher import App
from v2.classification_studio import default_studio_config


class ReceivingGuardTests(unittest.TestCase):
    def test_multiple_roots_extract_distinct_same_name_workbooks_and_preserve_links(self):
        import time
        import shutil
        import xlsxwriter
        from nmdc_profiler.source_scope import root_namespace
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            a, b = root / "DATA_A", root / "DATA_B"
            for folder, number in ((a, "2701-PR-001"), (b, "2701-PR-002")):
                (folder / "METHODS").mkdir(parents=True)
                with xlsxwriter.Workbook(str(folder / "METHODS" / "2701_Methods_Register.xlsx")) as wb:
                    ws = wb.add_worksheet("Procedures")
                    ws.write_row(0,0,["Document No.","Document Title","Revision","Event Date"])
                    ws.write_row(1,0,[number,"Pipeline procedure "+number,"01","2026-01-10"])
            rel = "METHODS/2701_Methods_Register.xlsx"
            qualified = root_namespace(b)+"/"+rel
            before = {p:hashlib.sha256(p.read_bytes()).hexdigest() for p in (a/rel,b/rel)}
            app = App(root / "workspace", native_host=True)
            def scan():
                app.start(False)
                deadline = time.monotonic()+40
                while app.job["status"]=="running" and time.monotonic()<deadline:
                    time.sleep(.05)
                self.assertEqual(app.job["status"],"complete",app.job)
                return app.proposal()
            try:
                app.mutate_source_roots({"action":"add","selected_path":str(a)})
                result=app.mutate_source_roots({"action":"add","selected_path":str(b)})
                secondary=result["roots"][1]["id"]
                files=app.discover_files()["files"]
                self.assertEqual({f["relative_path"] for f in files},{rel,qualified})
                proposal=scan()
                self.assertEqual({f["Source File"] for f in proposal["files"]},{rel,qualified})
                app.save_choices(proposal);app.approve({"run":proposal["run"]})
                approved_run=app.approved()["run_id"]
                rows=app.view("events")
                self.assertEqual({r["Document No."] for r in rows},{"2701-PR-001","2701-PR-002"})
                self.assertEqual({r["Source Family"] for r in rows},{"METHODS"})
                # Windows temporary directories may use an 8.3 alias; verify actual file identities.
                self.assertEqual({Path(r["Source Workbook Path"]).resolve(strict=True) for r in rows},{(a/rel).resolve(strict=True),(b/rel).resolve(strict=True)})
                self.assertEqual(len({r["Event_Key"] for r in rows}),2)

                # Source unavailable is not a request to delete its records.
                moved=b.with_name("OFFLINE")
                b.rename(moved)
                with self.assertRaises((OSError,ValueError)):
                    app.start(False)
                self.assertEqual(app.approved()["run_id"],approved_run)
                moved.rename(b)

                # Explicit exclusion of one root-qualified source cannot affect the same
                # filename in the other root; defer preserves the prior contribution.
                app.source_choice({"choices":[{"source":qualified,"include":False,"note":"Defer secondary"}]})
                discovered={r["relative_path"]:r for r in app.discover_files()["files"]}
                self.assertTrue(discovered[rel]["included"])
                self.assertFalse(discovered[qualified]["included"])
                proposal=scan()
                for row in proposal["files"]:
                    if row["Source File"]==qualified:
                        row["Accept Update?"]=False
                        row["Owner Note"]="Retain approved secondary contribution"
                app.save_choices(proposal);app.approve({"run":proposal["run"]})
                self.assertEqual(len(app.approved()["records"]),2)
                for path,digest in before.items():
                    self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),digest)

                # Identical bytes in distinct selected roots must be reported, not duplicated.
                app.source_choice({"choices":[{"source":qualified,"include":True,"note":""}]})
                shutil.copy2(a/rel,b/rel)
                proposal=scan()
                self.assertTrue(any(f["Flag Code"]=="CROSS_ROOT_EXACT_DUPLICATE" for f in proposal["flags"]))
                self.assertEqual(len(app.approved()["records"]),2)
            finally:
                app.invalidate();app.lock.close()

    def test_classification_remains_approved_only_and_required_blocks(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            data = root / "DATA"
            data.mkdir()
            source = data / "register.xlsx"
            source.write_bytes(b"synthetic fixture")
            source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
            app = App(root / "workspace")

            def records(_p, rel):
                return [{
                    "Event_Key": "E1", "Global_Document_Key": "D1",
                    "Revision_Key": "D1|00", "Project No.": "0001",
                    "Source Family": "METHODS", "Document No.": "D1",
                    "Document Title": "Synthetic Pipeline", "Revision": "00",
                    "Event Date": "2026-11-20", "Event Status": "IFC",
                    "Source File": rel, "Source Sheet": "Register",
                    "Source Row": 2, "Source Cell": "A2",
                    "Document_Row_Flag": 1, "Revision_Row_Flag": 1,
                    "Is_Latest_Revision": 1, "Is_Latest_Event": 1,
                }]

            def stage(config):
                result = stage_update(
                    data_dir=data, state_dir=app.state, processor=records,
                    full_rescan=True,
                    finalize_stage=lambda directory, summary:
                        (_write_json_atomic(directory / "classification_studio.json", config) or summary),
                )
                app.settings["requires_rescan"] = False
                app.save_settings()
                p = app.proposal()
                self.assertEqual(p["run"], result["run_id"])
                d = app.draft_choices({"run": p["run"], "files": p["files"], "draft_version": p["draft_version"]})
                app.save_choices({"run": p["run"], "files": p["files"], "draft_version": d["draft_version"]})
                return p["run"]

            try:
                empty = default_studio_config()
                first = stage(empty)
                app.approve({"run": first})
                self.assertNotIn("Vessel Name", app.multisheet_datasets()["index_fields"])
                app.set_workflow_mode({"mode": "new"})
                self.assertEqual(app.studio_preview_documents(), [])
                self.assertEqual(app.approved()["run_id"], first)
                app.set_workflow_mode({"mode": "update"})

                config = default_studio_config()
                config["fields"] = [{
                    "id": "vessel", "name": "Vessel Name", "heading": "Vessel Name",
                    "method": "conditional_rules", "requirement": "required",
                    "rules": [{"enabled": True, "priority": 1, "logic": "ALL",
                               "assigned_value": "SEP-650", "conditions": [{
                                   "field": "Document Title", "operator": "CONTAINS_ANY",
                                   "terms": ["not present"]}]}],
                }]
                app.save_classification_studio(config)
                self.assertTrue(app.settings["requires_rescan"])
                self.assertNotIn("Vessel Name", app.multisheet_datasets()["index_fields"])
                blocked = stage(config)
                with self.assertRaisesRegex(ValueError, "unresolved classification"):
                    app.approve({"run": blocked})
                self.assertEqual(app.approved()["run_id"], first)

                config["fields"][0]["rules"][0]["conditions"][0]["terms"] = ["Pipeline"]
                app.save_classification_studio(config)
                good = stage(config)
                app.approve({"run": good})
                self.assertEqual(app.multisheet_datasets()["index_rows"][0]["Vessel Name"], "SEP-650")
                config["fields"][0]["rules"][0]["assigned_value"] = "SEP-750"
                app.save_classification_studio(config)
                self.assertEqual(app.multisheet_datasets()["index_rows"][0]["Vessel Name"], "SEP-650")
                preview=app.preview_classification_field({"field":config["fields"][0],"studio":config})
                self.assertEqual(preview["rows"][0]["previous_value"],"SEP-650")
                self.assertEqual(preview["rows"][0]["value"],"SEP-750")
                self.assertEqual(preview["rows"][0]["impact"],"CHANGED")
                self.assertEqual(preview["impact_counts"]["CHANGED"],1)
                self.assertTrue(preview["rows"][0]["applicable"])
                self.assertEqual(app.multisheet_datasets()["index_rows"][0]["Vessel Name"],"SEP-650")
                self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(), source_hash)
            finally:
                app.invalidate()
                app.lock.close()

    def test_new_search_actual_engine_isolated_and_deferral_does_not_inherit(self):
        import time
        import xlsxwriter

        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            old, new = root / "OLD_DATA", root / "NEW_DATA"
            def make_register(folder, filename, number, title):
                (folder / "METHODS").mkdir(parents=True, exist_ok=True)
                path = folder / "METHODS" / filename
                with xlsxwriter.Workbook(str(path)) as wb:
                    ws = wb.add_worksheet("Procedures")
                    ws.write_row(0, 0, ["Document No.", "Document Title", "Revision", "Event Date"])
                    ws.write_row(1, 0, [number, title, "01", "2026-01-10"])
                return path

            old_path = make_register(old, "2701_Methods_Register.xlsx", "2701-PR-001", "Old procedure")
            new_path = make_register(new, "2701_Methods_Register.xlsx", "2701-PR-002", "New procedure")
            other_path = make_register(new, "2702_Methods_Register.xlsx", "2702-PR-003", "Other procedure")
            hashes = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in (old_path, new_path, other_path)}
            app = App(root / "workspace", native_host=True)

            def scan():
                app.start(False)
                deadline = time.monotonic() + 30
                while app.job["status"] == "running" and time.monotonic() < deadline:
                    time.sleep(.05)
                self.assertEqual(app.job["status"], "complete", app.job)
                return app.proposal()

            try:
                app.select({"selected_path": str(old)})
                first = scan()
                app.save_choices(first)
                app.approve({"run": first["run"]})
                first_run = app.approved()["run_id"]
                first_records = app.approved()["records"]
                self.assertEqual({r["Document No."] for r in first_records}, {"2701-PR-001"})

                app.set_workflow_mode({"mode": "new"})
                app.select({"selected_path": str(new)})
                self.assertEqual(app.studio_preview_documents(), [])
                app.set_workflow_mode({"mode": "update"})
                self.assertEqual(app.source(), old.resolve())
                self.assertEqual(app.approved()["run_id"], first_run)

                app.set_workflow_mode({"mode": "new"})
                app.select({"selected_path": str(new)})
                proposal = scan()
                self.assertEqual(proposal["summary"]["mode"], "NEW_SEARCH")
                self.assertEqual(proposal["summary"]["approved_base_run_id"], first_run)
                self.assertEqual(proposal["summary"]["source_counts"]["REMOVED"], 0)
                self.assertEqual(app.approved()["records"], first_records)
                self.assertEqual({r["Change Type"] for r in proposal["files"]}, {"NEW"})
                with self.assertRaisesRegex(ValueError, "Resolve or reject"):
                    app.set_workflow_mode({"mode": "update"})

                # A deferred file has the same relative path as the previous index.
                for row in proposal["files"]:
                    if row["Source File"].endswith("2701_Methods_Register.xlsx"):
                        row["Accept Update?"] = False
                        row["Owner Note"] = "Defer new source; do not inherit old."
                app.save_choices(proposal)
                app.approve({"run": proposal["run"]})
                self.assertEqual({r["Document No."] for r in app.approved()["records"]}, {"2702-PR-003"})
                self.assertEqual(app.settings["workflow_mode"], "update")
                self.assertTrue((app.state / "approved" / "versions" / first_run / "records.jsonl").is_file())
                self.assertEqual(app.approved()["manifest"]["data_dir"], str(new.resolve()))
                for path, digest in hashes.items():
                    self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), digest)
            finally:
                app.invalidate()
                app.lock.close()



if __name__ == "__main__":
    unittest.main()
