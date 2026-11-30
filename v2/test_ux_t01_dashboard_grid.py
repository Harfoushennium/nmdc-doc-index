"""T01 (#57) tests: Guided Dashboard, multi-source folders, New/Update isolation, portfolio, and shared grid."""
import json
import shutil
import subprocess
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from pathlib import Path

from nmdc_profiler.update_engine import approve_stage, stage_update
from v2.launcher import App, server_for


class UxT01DashboardAndGridTests(unittest.TestCase):
    def test_multi_source_roots_overlap_remove_undo_and_disk_safety(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src_a = root / "DATA_A"; src_a.mkdir()
            (src_a / "a.xlsx").write_bytes(b"keep-me-a")
            src_b = root / "DATA_B"; src_b.mkdir()
            (src_b / "b.xlsx").write_bytes(b"keep-me-b")
            child_of_a = src_a / "sub"; child_of_a.mkdir()
            workspace = root / "workspace"

            app = App(workspace, native_host=True)
            try:
                # Cancel adds nothing.
                res = app.mutate_source_roots({"action": "add", "selected_path": ""})
                self.assertTrue(res["cancelled"])
                self.assertEqual(res["roots"], [])

                # Add two disjoint roots.
                r1 = app.mutate_source_roots({"action": "add", "selected_path": str(src_a)})
                r2 = app.mutate_source_roots({"action": "add", "selected_path": str(src_b)})
                self.assertEqual(len(r2["roots"]), 2)
                self.assertEqual(Path(app.settings["data_dir"]), src_a.resolve())

                # Overlap with workspace or existing root is refused without mutation.
                with self.assertRaises(ValueError):
                    app.mutate_source_roots({"action": "add", "selected_path": str(workspace)})
                with self.assertRaises(ValueError):
                    app.mutate_source_roots({"action": "add", "selected_path": str(child_of_a)})
                self.assertEqual(len(app.list_source_roots()), 2)

                # Exact checkbox selection is distinct from row highlight and disk removal.
                id_b=r2["roots"][1]["id"]
                selected=app.mutate_source_roots({"action":"set_included","ids":[id_b]})
                self.assertEqual([r["id"] for r in selected["roots"] if r["enabled"]],[id_b])
                self.assertEqual(Path(app.settings["data_dir"]),src_b.resolve())
                with self.assertRaises(ValueError):app.mutate_source_roots({"action":"set_included","ids":["unknown"]})
                self.assertEqual([r["id"] for r in app.list_source_roots() if r["enabled"]],[id_b])
                app.mutate_source_roots({"action":"set_included","ids":[]})
                self.assertNotIn("data_dir",app.settings)
                app.mutate_source_roots({"action":"undo"})
                self.assertEqual(Path(app.settings["data_dir"]),src_b.resolve())
                app.mutate_source_roots({"action":"undo"})
                self.assertEqual(Path(app.settings["data_dir"]),src_a.resolve())

                # Toggle disabled -> remove -> undo restores configuration, and disk files remain untouched.
                id_a = r1["roots"][0]["id"]
                toggled = app.mutate_source_roots({"action": "toggle", "ids": [id_a], "enabled": False})
                self.assertFalse(next(x for x in toggled["roots"] if x["id"] == id_a)["enabled"])
                self.assertEqual(Path(app.settings["data_dir"]), src_b.resolve())

                removed = app.mutate_source_roots({"action": "remove", "ids": [id_a]})
                self.assertEqual(len(removed["roots"]), 1)
                self.assertTrue((src_a / "a.xlsx").is_file())
                self.assertEqual((src_a / "a.xlsx").read_bytes(), b"keep-me-a")

                undone = app.mutate_source_roots({"action": "undo"})
                self.assertEqual(len(undone["roots"]), 2)
            finally:
                app.invalidate(); app.lock.close()

    def test_dashboard_portfolio_dynamic_main_groups_and_new_vs_update_mode(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            data = root / "DATA"; (data / "METHODS").mkdir(parents=True)
            (data / "METHODS" / "wb.xlsx").write_bytes(b"fixture")
            app = App(root / "workspace", native_host=True)
            try:
                # Initially no approved index -> Update mode refused, New mode allowed.
                with self.assertRaises(ValueError):
                    app.set_workflow_mode({"mode": "update"})
                self.assertEqual(app.set_workflow_mode({"mode": "new"})["workflow_mode"], "new")

                staged = stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=lambda _p, rel: [
                        {
                            "Event_Key": "E1", "Global_Document_Key": "D1", "Revision_Key": "R1",
                            "Project No.": "2701", "Source Family": "METHODS", "Discipline": "Pipeline",
                            "Document No.": "2701-PR-001", "Document Title": "Lay Procedure", "Revision": "01",
                            "Document_Row_Flag": 1, "Revision_Row_Flag": 1, "Is_Latest_Revision": 1, "Is_Latest_Event": 1,
                            "Source File": rel, "Source Sheet": "Proc", "Source Row": 2, "Source Cell": "A2",
                        },
                        {
                            "Event_Key": "E2", "Global_Document_Key": "D2", "Revision_Key": "R2",
                            "Project No.": "2701", "Source Family": "TECH", "Discipline": "Structural",
                            "Document No.": "2701-DR-001", "Document Title": "Lift Drawing", "Revision": "00",
                            "Document_Row_Flag": 1, "Revision_Row_Flag": 1, "Is_Latest_Revision": 1, "Is_Latest_Event": 1,
                            "Source File": rel, "Source Sheet": "Drw", "Source Row": 3, "Source Cell": "A3",
                        },
                    ],
                )
                approve_stage(app.state, staged["run_id"])
                app.invalidate()
                app.mutate_source_roots({"action": "add", "selected_path": str(data)})

                # New Search mode fades prior approved index without losing it.
                dash_new = app.dashboard()
                self.assertTrue(dash_new["workflow"]["prior_index_faded"])
                self.assertEqual(dash_new["portfolio"]["project_count"], 1)
                self.assertEqual(dash_new["portfolio"]["main_groups"], ["METHODS", "TECH"])
                proj = dash_new["portfolio"]["projects"][0]
                self.assertEqual(proj["project_no"], "2701")
                self.assertEqual(proj["documents"], 2)
                self.assertEqual(proj["groups"], {"METHODS": 1, "TECH": 1})

                # Switch to Update Existing Index mode -> prior index active.
                app.set_workflow_mode({"mode": "update"})
                dash_upd = app.dashboard()
                self.assertFalse(dash_upd["workflow"]["prior_index_faded"])
                self.assertEqual(dash_upd["workflow"]["next_action"]["label"], "Discover Files")
            finally:
                app.invalidate(); app.lock.close()

    def test_grid_js_and_http_serving(self):
        node = shutil.which("node")
        if node:
            subprocess.run([node, str(Path(__file__).parent / "desktop/tests/grid.cjs")], check=True, timeout=15)
        with tempfile.TemporaryDirectory() as td:
            app = App(Path(td) / "ws", native_host=True)
            srv = server_for(app)
            t = threading.Thread(target=srv.serve_forever, daemon=True); t.start()
            origin = f"http://127.0.0.1:{srv.server_port}"
            try:
                with urllib.request.urlopen(origin + "/grid.js", timeout=5) as resp:
                    self.assertIn(b"NmdcGrid", resp.read())
                with urllib.request.urlopen(origin + "/", timeout=5) as resp:
                    html = resp.read().decode("utf-8")
                    for label in ("Dashboard", "Files", "Classification", "Review", "Results", "History", "Settings", "Help / Report Issue"):
                        self.assertIn(label, html)
                    self.assertNotIn("Sources &amp; jobs", html)
            finally:
                srv.shutdown(); t.join(5); srv.server_close(); app.invalidate(); app.lock.close()


if __name__ == "__main__":
    unittest.main()
