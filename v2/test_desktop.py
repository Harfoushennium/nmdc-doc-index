"""Public native-selection semantics and pure desktop launch policy."""
import json
import os
import shutil
import subprocess
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from pathlib import Path

from v2.launcher import App, server_for
from v2.native_dialogs import pick_path


class NativeSelectionTests(unittest.TestCase):
    def test_native_cancel_leaves_settings_and_approved_state_untouched(self):
        with tempfile.TemporaryDirectory() as directory:
            app = App(Path(directory) / "workspace")
            try:
                before = dict(app.settings)
                self.assertEqual(app.select({"selected_path": ""}), before)
                self.assertEqual(app.preview_legacy({"selected_path": ""}), {"cancelled": True})
                self.assertEqual(app.restore_copy({"selected_path": ""}), {"status": "cancelled"})
                self.assertEqual(app.settings, before)
                self.assertEqual(app.approved()["records"], [])
            finally:
                app.invalidate(); app.lock.close()

    def test_selected_paths_reject_invalid_types_files_missing_and_overlap(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); source = root / "DATA"; source.mkdir()
            file = source / "a.txt"; file.write_text("fixture")
            for value in (None, [], 12, "bad\x00path", str(file), str(root / "missing")):
                with self.assertRaises((ValueError, OSError)):
                    pick_path({"selected_path": value}, "test")
            with self.assertRaises(ValueError):
                pick_path({"selected_path": str(file)}, "test", archive=True)
            app = App(root / "workspace")
            try:
                app.select({"selected_path": str(source)})
                self.assertEqual(Path(app.settings["data_dir"]), source.resolve())
                with self.assertRaises(ValueError):
                    app.select({"selected_path": str(app.root)})
                self.assertEqual(Path(app.settings["data_dir"]), source.resolve())
                self.assertTrue(app.settings["requires_rescan"])
                self.assertEqual(file.read_text(), "fixture")
            finally:
                app.invalidate(); app.lock.close()

    def test_owned_recovery_selection_restores_only_to_new_workspace(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); app = App(root / "workspace")
            try:
                bundle = app.backup("native selection test")
                result = app.restore_copy({"selected_path": bundle["path"]})
                self.assertNotEqual(Path(result["workspace"]), app.root)
                self.assertTrue(Path(result["workspace"]).is_dir())
                self.assertEqual(app.approved()["records"], [])
            finally:
                app.invalidate(); app.lock.close()

    def test_native_http_selection_keeps_token_origin_and_workspace_validation(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); source = root / "DATA"; source.mkdir()
            app = App(root / "workspace"); server = server_for(app)
            thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
            origin = "http://127.0.0.1:" + str(server.server_port)
            def request(path, body, *, token=True):
                headers = {"Content-Type": "application/json", "Origin": origin}
                if token: headers["Authorization"] = "Bearer " + app.token
                return urllib.request.urlopen(urllib.request.Request(origin + path, json.dumps(body).encode(), headers), timeout=5)
            try:
                with self.assertRaises(urllib.error.HTTPError) as denied:
                    request("/api/select", {"selected_path": str(source)}, token=False)
                self.assertEqual(denied.exception.code, 403)
                with request("/api/select", {"selected_path": str(source)}) as response:
                    self.assertEqual(Path(json.load(response)["data_dir"]), source.resolve())
                with urllib.request.urlopen(origin + "/desktop_bridge.js") as response:
                    self.assertIn(b"nmdcDesktopSelection", response.read())
                with request("/api/exit", {}) as response:
                    self.assertEqual(json.load(response)["status"], "closing")
            finally:
                server.shutdown(); thread.join(5); server.server_close(); app.invalidate(); app.lock.close()

    def test_desktop_bridge_browser_and_native_roundtrip(self):
        node = shutil.which("node")
        if not node: self.skipTest("Node is required for frontend bridge behavioral checks")
        subprocess.run([node, str(Path(__file__).parent / "desktop/tests/bridge.cjs")], check=True, timeout=15)

    @unittest.skipUnless(os.name == "nt", "Windows native command-line/origin policy harness")
    def test_compiled_shell_policy(self):
        compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
        if not compiler.exists(): self.skipTest(".NET Framework build compiler unavailable")
        desktop = Path(__file__).parent / "desktop"
        with tempfile.TemporaryDirectory() as directory:
            binary = Path(directory) / "ShellPolicyTests.exe"
            subprocess.run([str(compiler), "/nologo", "/out:" + str(binary), str(desktop / "ShellPolicy.cs"),
                            str(desktop / "tests/ShellPolicyTests.cs")], check=True, timeout=30)
            subprocess.run([str(binary)], check=True, timeout=10)

    @unittest.skipUnless(os.name == "nt", "Windows atomic native export delivery")
    def test_native_export_delivery_protects_sources_and_preserves_previous_outputs(self):
        compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
        if not compiler.exists(): self.skipTest(".NET Framework build compiler unavailable")
        desktop = Path(__file__).parent / "desktop"
        with tempfile.TemporaryDirectory() as directory:
            binary = Path(directory) / "ExportDeliveryTests.exe"
            subprocess.run([str(compiler), "/nologo", "/out:" + str(binary), str(desktop / "ExportDelivery.cs"),
                            str(desktop / "tests/ExportDeliveryTests.cs")], check=True, timeout=30)
            subprocess.run([str(binary)], check=True, timeout=15)

    def test_n01_n02_n10_native_host_startup_unicode_single_writer_and_idle_exit(self):
        import re, sys, urllib.parse
        with tempfile.TemporaryDirectory() as directory:
            workspace = Path(directory) / "NMDC Space 日本語"
            env = os.environ.copy()
            env["PYTHONPATH"] = str(Path(__file__).resolve().parents[1])
            proc = subprocess.Popen(
                [sys.executable, "-m", "v2.launcher", "--workspace", str(workspace), "--no-browser", "--native-host"],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                env=env,
            )
            try:
                line = proc.stdout.readline().strip()
                prefix = "NMDC V2 running. Close using Exit in the app. "
                self.assertTrue(line.startswith(prefix), line)
                url = line[len(prefix):]
                parsed = urllib.parse.urlsplit(url)
                self.assertEqual(parsed.scheme, "http")
                self.assertEqual(parsed.hostname, "127.0.0.1")
                self.assertTrue(parsed.port and parsed.port != 80)
                self.assertEqual(parsed.path, "/")
                self.assertRegex(parsed.fragment, r"^[A-Za-z0-9_-]{32,128}$")
                origin = f"http://127.0.0.1:{parsed.port}"
                token = parsed.fragment

                # Second writer to same workspace fails closed without affecting first instance.
                second = subprocess.run(
                    [sys.executable, "-m", "v2.launcher", "--workspace", str(workspace), "--no-browser", "--native-host"],
                    capture_output=True,
                    text=True,
                    timeout=15,
                    env=env,
                )
                self.assertNotEqual(second.returncode, 0)
                self.assertIsNone(proc.poll())

                # Dashboard HTML & bridge served cleanly.
                with urllib.request.urlopen(origin + "/", timeout=5) as resp:
                    html = resp.read().decode("utf-8")
                    self.assertIn("Dashboard", html)
                    self.assertIn("/desktop_bridge.js", html)

                # Foreign origin denied (N10) without mutating settings.
                req_foreign = urllib.request.Request(
                    origin + "/api/select",
                    json.dumps({"selected_path": str(directory)}).encode(),
                    {"Content-Type": "application/json", "Origin": "https://evil.example", "Authorization": "Bearer " + token},
                )
                with self.assertRaises(urllib.error.HTTPError) as denied:
                    urllib.request.urlopen(req_foreign, timeout=5)
                self.assertEqual(denied.exception.code, 403)

                # --native-host refuses unowned Tk fallback when selected_path is omitted.
                req_no_path = urllib.request.Request(
                    origin + "/api/select",
                    json.dumps({}).encode(),
                    {"Content-Type": "application/json", "Origin": origin, "Authorization": "Bearer " + token},
                )
                with self.assertRaises(urllib.error.HTTPError) as bad:
                    urllib.request.urlopen(req_no_path, timeout=5)
                self.assertEqual(bad.exception.code, 400)
                self.assertIn("owned native selection", bad.exception.read().decode("utf-8"))

                # Idle authenticated Exit stops cleanly and releases lock.
                req_exit = urllib.request.Request(
                    origin + "/api/exit",
                    b"{}",
                    {"Content-Type": "application/json", "Origin": origin, "Authorization": "Bearer " + token},
                )
                with urllib.request.urlopen(req_exit, timeout=5) as resp:
                    self.assertEqual(json.load(resp)["status"], "closing")
                self.assertEqual(proc.wait(timeout=10), 0)

                # Lock released: a fresh App can now open the same Unicode workspace.
                reopened = App(workspace, native_host=True)
                try:
                    self.assertEqual(reopened.approved()["records"], [])
                finally:
                    reopened.invalidate(); reopened.lock.close()
            finally:
                if proc.poll() is None:
                    proc.kill()
                    proc.wait(timeout=5)
                proc.stdout.close(); proc.stderr.close()

    def test_n03_n04_native_selection_full_rescan_report_migration_and_recovery(self):
        import hashlib, time, xlsxwriter
        from nmdc_profiler.update_engine import approve_stage, stage_update

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            project = root / "Project With Space"
            data = project / "DATA"
            (data / "METHODS").mkdir(parents=True)
            wb_path = data / "METHODS" / "2701_Methods_Register.xlsx"
            with xlsxwriter.Workbook(str(wb_path)) as wb:
                ws = wb.add_worksheet("Procedures")
                ws.write_row(0, 0, ["Document No.", "Document Title", "Revision", "Event Date"])
                ws.write_row(1, 0, ["2701-PR-001", "Native Scan Fixture", "01", "2026-01-15"])
            source_sha_before = hashlib.sha256(wb_path.read_bytes()).hexdigest()

            reports_outside = root / "Outside Reports"
            reports_outside.mkdir()
            workspace = root / "Active Workspace"
            app = App(workspace, native_host=True)
            try:
                # 1. Native DATA selection -> Full Rescan -> Staged Proposal only (no auto-approval) & read-only DATA.
                app.select({"selected_path": str(data)})
                self.assertEqual(Path(app.settings["data_dir"]), data.resolve())
                # Cancel leaves configured DATA untouched.
                app.select({"selected_path": ""})
                self.assertEqual(Path(app.settings["data_dir"]), data.resolve())

                app.start(True)
                deadline = time.time() + 20
                while app.job["status"] == "running" and time.time() < deadline:
                    time.sleep(0.05)
                self.assertEqual(app.job["status"], "complete", app.job)
                prop = app.proposal()
                self.assertTrue(prop["run"])
                self.assertEqual(len(prop["files"]), 1)
                self.assertEqual(app.approved()["records"], [])
                self.assertEqual(hashlib.sha256(wb_path.read_bytes()).hexdigest(), source_sha_before)

                # 2. Report destination rejects workspace, DATA, and project root; accepts separate outside folder.
                for bad_report in (workspace, data, project):
                    with self.assertRaises(ValueError):
                        app.select_report_directory({"selected_path": str(bad_report)})
                self.assertNotIn("report_parent", app.settings)
                app.select_report_directory({"selected_path": str(reports_outside)})
                self.assertEqual(Path(app.settings["report_parent"]), reports_outside.resolve())
                # Cancel preserves existing report_parent.
                app.select_report_directory({"selected_path": ""})
                self.assertEqual(Path(app.settings["report_parent"]), reports_outside.resolve())

                # 3. Synthetic legacy preview + moved-DATA remap + cancel + clear + isolated import.
                legacy = root / "Legacy Fixture"; legacy.mkdir()
                shutil.copytree(app.config, legacy / "config")
                moved_data = root / "Moved DATA"; (moved_data / "METHODS").mkdir(parents=True)
                moved_wb = moved_data / "METHODS" / "2701_Methods_Register.xlsx"
                shutil.copy2(wb_path, moved_wb)
                staged_leg = stage_update(
                    data_dir=data,
                    state_dir=legacy / "runtime",
                    processor=lambda _p, rel: [{
                        "Event_Key": "EV-LEG-1",
                        "Global_Document_Key": "DOC-LEG-1",
                        "Revision_Key": "REV-LEG-1",
                        "Document No.": "2701-PR-001",
                        "Document Title": "Legacy Fixture",
                        "Project No.": "2701",
                        "Revision": "01",
                        "Source File": rel,
                        "Source Sheet": "Procedures",
                        "Source Row": 2,
                        "Source Cell": "A2",
                    }],
                )
                approve_stage(legacy / "runtime", staged_leg["run_id"])
                preview = app.preview_legacy({"selected_path": str(legacy)})
                self.assertEqual(preview["blockers"], [])
                # Overlap with active workspace rejected.
                with self.assertRaises(ValueError):
                    app.select_migration_source({"selected_path": str(workspace)})
                remapped = app.select_migration_source({"selected_path": str(moved_data)})
                self.assertEqual(Path(remapped["source_root"]), moved_data.resolve())
                # Cancel preserves current remap; clear removes it.
                cancelled = app.select_migration_source({"selected_path": ""})
                self.assertTrue(cancelled["cancelled"])
                self.assertEqual(Path(cancelled["source_root"]), moved_data.resolve())
                cleared = app.select_migration_source({"clear": True})
                self.assertTrue(cleared["cleared"])
                remapped = app.select_migration_source({"selected_path": str(moved_data)})
                migrated = app.migrate_legacy({
                    "confirm": "MIGRATE",
                    "preview_sha256": preview["preview_sha256"],
                    "source_root": remapped["source_root"],
                })
                migrated_path = Path(migrated["workspace"])
                self.assertTrue(migrated_path.is_dir())
                self.assertNotEqual(migrated_path, workspace.resolve())
                self.assertEqual(app.approved()["records"], [])
                self.assertEqual(hashlib.sha256(wb_path.read_bytes()).hexdigest(), source_sha_before)

                # 4. Recovery ZIP selection cancel & isolated restore.
                bundle = app.backup("n04 recovery check")
                self.assertEqual(app.restore_copy({"selected_path": ""}), {"status": "cancelled"})
                restored = app.restore_copy({"selected_path": bundle["path"]})
                self.assertTrue(Path(restored["workspace"]).is_dir())
                self.assertNotEqual(Path(restored["workspace"]), workspace.resolve())
            finally:
                app.invalidate(); app.lock.close()

    def test_n07_n08_native_export_preflight_consent_and_ooxml_integrity(self):
        import io, urllib.parse, zipfile
        from xml.etree import ElementTree as ET
        from nmdc_profiler.update_engine import approve_stage, stage_update

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            data = root / "DATA"; (data / "METHODS").mkdir(parents=True)
            wb_file = data / "METHODS" / "register.xlsx"; wb_file.write_bytes(b"export-fixture")
            app = App(root / "workspace", native_host=True)
            server = server_for(app)
            thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
            origin = f"http://127.0.0.1:{server.server_port}"

            def get(path_and_query):
                req = urllib.request.Request(
                    origin + path_and_query,
                    headers={"Authorization": "Bearer " + app.token, "Origin": origin},
                )
                return urllib.request.urlopen(req, timeout=10)

            try:
                # 1. Empty export produces valid one-sheet, one-table XLSX with zero fabricated rows.
                with get("/api/export-plan?scope=events&format=xlsx") as r:
                    empty_plan = json.load(r)
                self.assertEqual(empty_plan["rows"], 0)
                q = urllib.parse.urlencode({"scope": "events", "format": "xlsx", "run": empty_plan["run"], "preview": empty_plan["preview"]})
                with get("/api/export?" + q) as r:
                    empty_xlsx = r.read()
                with zipfile.ZipFile(io.BytesIO(empty_xlsx)) as z:
                    self.assertIsNone(z.testzip())
                    self.assertIn("xl/tables/table1.xml", z.namelist())
                    self.assertIn(b'name="INDEX"', z.read("xl/workbook.xml"))

                # 2. Approve fixture with leading zeros, formula-like literal text, pre-1900 date, and unsupported link scheme.
                staged = stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=lambda _p, rel: [{
                        "Event_Key": "EV-EXP-1",
                        "Global_Document_Key": "DOC-EXP-1",
                        "Revision_Key": "REV-EXP-1",
                        "Document No.": "00042",
                        "Document Title": "=CMD|'/C calc'!A0",
                        "Project No.": "0019",
                        "Revision": "00",
                        "Event Date": "1895-05-01",
                        "Document_Row_Flag": 1,
                        "Revision_Row_Flag": 1,
                        "Is_Latest_Revision": 1,
                        "Is_Latest_Event": 1,
                        "Document Link": "javascript:alert(1)",
                        "Original_Hyperlink_Target": "javascript:alert(1)",
                        "Source File": rel,
                        "Source Sheet": "Procedures",
                        "Source Row": 2,
                        "Source Cell": "A2",
                    }],
                )
                approve_stage(app.state, staged["run_id"])
                app.invalidate()

                for scope in ("events", "documents", "revisions"):
                    with get(f"/api/export-plan?scope={scope}&format=xlsx") as r:
                        plan = json.load(r)
                    self.assertEqual(plan["rows"], 1, scope)
                    if scope == "events":
                        self.assertEqual(len(plan["date_exceptions"]), 1, scope)
                    self.assertGreaterEqual(len(plan["exceptions"]), 1, scope)

                    # Missing required consent MUST fail closed (400).
                    base_params = {"scope": scope, "format": "xlsx", "run": plan["run"], "preview": plan["preview"]}
                    if plan["date_exceptions"]:
                        with self.assertRaises(urllib.error.HTTPError) as refused_dates:
                            get("/api/export?" + urllib.parse.urlencode(base_params))
                        self.assertEqual(refused_dates.exception.code, 400)
                        base_params["literal_dates"] = "confirmed"

                    with self.assertRaises(urllib.error.HTTPError) as refused_links:
                        get("/api/export?" + urllib.parse.urlencode(base_params))
                    self.assertEqual(refused_links.exception.code, 400)

                    # Stale preview token MUST fail closed (400).
                    with self.assertRaises(urllib.error.HTTPError) as refused_stale:
                        get("/api/export?" + urllib.parse.urlencode({**base_params, "preview": "stale-token", "literal_links": "confirmed"}))
                    self.assertEqual(refused_stale.exception.code, 400)

                    # Consented export preserves leading zeros, literal formula text (no <f>), and literal target.
                    with get("/api/export?" + urllib.parse.urlencode({**base_params, "literal_links": "confirmed"})) as r:
                        raw = r.read()
                    with zipfile.ZipFile(io.BytesIO(raw)) as z:
                        self.assertIsNone(z.testzip())
                        self.assertIn("xl/tables/table1.xml", z.namelist())
                        self.assertNotIn(b"<f>", z.read("xl/worksheets/sheet1.xml"))
                        shared = "".join(ET.fromstring(z.read("xl/sharedStrings.xml")).itertext())
                        self.assertIn("00042", shared)
                        self.assertIn("=CMD|'/C calc'!A0", shared)
                        if scope == "events":
                            self.assertIn("1895-05-01", shared)
                        self.assertIn("javascript:alert(1)", shared)
            finally:
                server.shutdown(); thread.join(5); server.server_close(); app.invalidate(); app.lock.close()

    def test_n05_n06_n09_durable_review_mixed_approval_restart_and_interrupted_recovery(self):
        from nmdc_profiler.update_engine import stage_update

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            data = root / "DATA"; (data / "METHODS").mkdir(parents=True)
            f1 = data / "METHODS" / "file1.xlsx"; f1.write_bytes(b"v1-a")
            f2 = data / "METHODS" / "file2.xlsx"; f2.write_bytes(b"v1-b")
            workspace = root / "workspace"

            def proc(_p, rel):
                tag = "1" if "file1" in rel else "2"
                return [{
                    "Event_Key": f"EV-{tag}",
                    "Global_Document_Key": f"DOC-{tag}",
                    "Revision_Key": f"REV-{tag}",
                    "Document No.": f"2701-PR-00{tag}",
                    "Document Title": f"Procedure {tag}",
                    "Project No.": "2701",
                    "Revision": "01",
                    "Document_Row_Flag": 1,
                    "Revision_Row_Flag": 1,
                    "Is_Latest_Revision": 1,
                    "Is_Latest_Event": 1,
                    "Source File": rel,
                    "Source Sheet": "Procedures",
                    "Source Row": 2,
                    "Source Cell": "A2",
                }]

            app = App(workspace, native_host=True)
            try:
                app.select({"selected_path": str(data)})
                stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=proc,
                    post_process_flags=lambda: [{
                        "level": "REVIEW",
                        "code": "SOURCE_NEW",
                        "source": "METHODS/file1.xlsx",
                        "source_sheet": "Procedures",
                        "message": "New source register ready for review",
                    }],
                )
                app.settings["requires_rescan"] = False; app.save_settings()
                prop = app.proposal()
                self.assertEqual(len(prop["files"]), 2)
                # Edit file draft (accept file1, defer file2) and flag draft, then simulate host close/restart.
                for item in prop["files"]:
                    if "file1" in item["Source File"]:
                        item["Accept Update?"] = True
                        item["Owner Note"] = "Accept first register"
                    else:
                        item["Accept Update?"] = False
                        item["Owner Note"] = "Defer second register"
                d = app.draft_choices({"run": prop["run"], "files": prop["files"], "draft_version": prop["draft_version"]})
                flag_id = prop["flags"][0]["Flag ID"]
                app.edit_flags({"run": prop["run"], "flag_version": prop["flag_version"], "changes": [{"id": flag_id, "decision": "ACKNOWLEDGED", "comment": "Persisted note", "status": "ACKNOWLEDGED"}]}, False)
                # Save appearance via authenticated /api/preferences & saved index view (N06 persistence).
                srv = server_for(app)
                t = threading.Thread(target=srv.serve_forever, daemon=True); t.start()
                try:
                    org = f"http://127.0.0.1:{srv.server_port}"
                    pref_req = urllib.request.Request(
                        org + "/api/preferences",
                        json.dumps({"theme": "dark", "density": "compact"}).encode(),
                        {"Content-Type": "application/json", "Origin": org, "Authorization": "Bearer " + app.token},
                    )
                    with urllib.request.urlopen(pref_req, timeout=5) as resp:
                        self.assertEqual(json.load(resp)["theme"], "dark")
                finally:
                    srv.shutdown(); t.join(5); srv.server_close()
                app.save_view({"name": "MethodsOnly", "scope": "events", "query": '"2701-PR-001"', "column": "Document No.", "filters": {"Project No.": ["2701"]}, "columns": ["Document No.", "Document Title"]})
                # Dirty drafts MUST refuse approval.
                with self.assertRaises(ValueError):
                    app.approve({"run": prop["run"], "draft_version": d["draft_version"], "flag_version": app.proposal()["flag_version"]})
            finally:
                app.invalidate(); app.lock.close()

            # Simulate fresh native host restart: review drafts, flag drafts, preferences, and saved views all survive!
            restarted = App(workspace, native_host=True)
            try:
                self.assertEqual(restarted.settings["theme"], "dark")
                self.assertEqual(restarted.settings["density"], "compact")
                self.assertIn("MethodsOnly", restarted.settings["index_views"])
                r2 = restarted.proposal()
                self.assertTrue(r2["draft_dirty"])
                self.assertTrue(r2["flag_dirty"])
                by_file = {f["Source File"]: f for f in r2["files"]}
                self.assertEqual(by_file["METHODS/file1.xlsx"]["Owner Note"], "Accept first register")
                self.assertFalse(by_file["METHODS/file2.xlsx"]["Accept Update?"])
                self.assertEqual(r2["flags"][0]["User Comment"], "Persisted note")

                # Explicitly save choices and flag decisions, then approve mixed accept/defer.
                restarted.save_choices({"run": r2["run"], "files": r2["files"], "draft_version": r2["draft_version"]})
                restarted.edit_flags({"run": r2["run"], "flag_version": r2["flag_version"], "changes": []}, True)
                ready_prop = restarted.proposal()
                restarted.approve({"run": ready_prop["run"], "draft_version": ready_prop["draft_version"], "flag_version": ready_prop["flag_version"]})
                approved_events = restarted.approved()["records"]
                self.assertEqual([row["Event_Key"] for row in approved_events], ["EV-1"])

                # N06 search syntax works against approved index.
                found = restarted.query_page("events", query='"2701-PR-001" -nonexistent', column="Document No.")
                self.assertEqual(found["count"], 1)

                # Simulate crash / forced host loss during active scan -> interrupted-job recovery on next launch (N09).
                restarted.save_job({"status": "running", "phase": "Scan workbooks", "current": 1, "total": 2})
            finally:
                restarted.invalidate(); restarted.lock.close()

            recovered = App(workspace, native_host=True)
            try:
                self.assertEqual(recovered.job["status"], "interrupted")
                self.assertTrue(recovered.settings["requires_rescan"])
                self.assertEqual([row["Event_Key"] for row in recovered.approved()["records"]], ["EV-1"])
            finally:
                recovered.invalidate(); recovered.lock.close()

    def test_packaged_ui_assets_must_match_exact_source_bytes(self):
        from v2.package_rc import UI_ASSETS, verify_packaged_ui
        from tempfile import TemporaryDirectory
        from pathlib import Path
        with TemporaryDirectory() as td:
            root = Path(td) / "repo"
            built = Path(td) / "build"
            (root / "v2").mkdir(parents=True)
            (built / "_internal" / "v2").mkdir(parents=True)
            for name in UI_ASSETS:
                raw = ("approved build asset: " + name).encode()
                (root / "v2" / name).write_bytes(raw)
                (built / "_internal" / "v2" / name).write_bytes(raw)
            self.assertEqual(set(verify_packaged_ui(built, root)), set(UI_ASSETS))
            (built / "_internal" / "v2" / "app.js").write_bytes(b"stale application")
            with self.assertRaisesRegex(ValueError, "differs from checked-out source: app.js"):
                verify_packaged_ui(built, root)
            (built / "_internal" / "v2" / "app.js").unlink()
            with self.assertRaisesRegex(ValueError, "Missing deployed UI asset: app.js"):
                verify_packaged_ui(built, root)

    def test_n11_package_rc_validates_candidate_and_rejects_test_only_or_incomplete_builds(self):
        import hashlib
        from v2.package_rc import PINNED_WEBVIEW2_SDK, PINNED_WEBVIEW2_SHA256, REQUIRED_DESKTOP_FILES, validate_native_build

        def make_valid_build(path):
            path.mkdir(parents=True, exist_ok=True)
            for name in REQUIRED_DESKTOP_FILES:
                if name != "desktop-build.json":
                    (path / name).write_bytes(b"stub-" + name.encode("ascii"))
            with (path / "Launch.exe").open("ab") as handle:
                handle.write(b"NMDC-DESKTOP-HOST-KIND:CANDIDATE")
            meta = {
                "sdk": PINNED_WEBVIEW2_SDK,
                "sdk_sha256": PINNED_WEBVIEW2_SHA256,
                "runtime": "Installed .NET Framework 4.7.2+ and Evergreen WebView2 Runtime required",
                "host_kind": "CANDIDATE",
                "launch_sha256": hashlib.sha256((path / "Launch.exe").read_bytes()).hexdigest(),
                "engine_sha256": hashlib.sha256((path / "NMDC.Engine.exe").read_bytes()).hexdigest(),
            }
            (path / "desktop-build.json").write_text(json.dumps(meta), encoding="utf-8")
            return meta

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            # Valid candidate build passes.
            valid = root / "valid"
            meta = make_valid_build(valid)
            self.assertEqual(validate_native_build(valid)["host_kind"], "CANDIDATE")

            # TEST_ONLY host_kind MUST be rejected.
            test_only = root / "test-only"
            m = make_valid_build(test_only)
            m["host_kind"] = "TEST_ONLY"
            (test_only / "desktop-build.json").write_text(json.dumps(m), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "TEST_ONLY"):
                validate_native_build(test_only)

            relabelled = root / "relabelled-smoke"
            m = make_valid_build(relabelled)
            binary = relabelled / "Launch.exe"
            binary.write_bytes(binary.read_bytes().replace(b"HOST-KIND:CANDIDATE", b"HOST-KIND:TEST_ONLY"))
            m["launch_sha256"] = hashlib.sha256(binary.read_bytes()).hexdigest()
            (relabelled / "desktop-build.json").write_text(json.dumps(m), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "compiled host identity"):
                validate_native_build(relabelled)

            # Missing required WebView2 loader MUST be rejected.
            missing_loader = root / "missing-loader"
            make_valid_build(missing_loader)
            (missing_loader / "WebView2Loader.dll").unlink()
            with self.assertRaisesRegex(ValueError, "WebView2Loader.dll"):
                validate_native_build(missing_loader)

            # Mismatched SDK checksum MUST be rejected.
            bad_sdk = root / "bad-sdk"
            m = make_valid_build(bad_sdk)
            m["sdk_sha256"] = "0" * 64
            (bad_sdk / "desktop-build.json").write_text(json.dumps(m), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "pin mismatch"):
                validate_native_build(bad_sdk)

            # Mismatched or missing Launch.exe hash MUST be rejected.
            bad_hash = root / "bad-hash"
            make_valid_build(bad_hash)
            (bad_hash / "Launch.exe").write_bytes(b"tampered")
            with self.assertRaisesRegex(ValueError, "Launch.exe SHA-256"):
                validate_native_build(bad_hash)

            missing_hash = root / "missing-hash"
            m = make_valid_build(missing_hash)
            del m["launch_sha256"]
            (missing_hash / "desktop-build.json").write_text(json.dumps(m), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Launch.exe SHA-256"):
                validate_native_build(missing_hash)

            # Stray NativeSmoke file MUST be rejected.
            stray_smoke = root / "stray-smoke"
            make_valid_build(stray_smoke)
            (stray_smoke / "NativeSmoke.pdb").write_bytes(b"debug")
            with self.assertRaisesRegex(ValueError, "Test-only host artifact"):
                validate_native_build(stray_smoke)

            # Operational DATA / workbook MUST be rejected.
            with_data = root / "with-data"
            make_valid_build(with_data)
            (with_data / "DATA").mkdir()
            (with_data / "DATA" / "register.xlsx").write_bytes(b"op")
            with self.assertRaisesRegex(ValueError, "Operational"):
                validate_native_build(with_data)
