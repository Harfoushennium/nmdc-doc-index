"""Receiving-review safety regressions. Use synthetic workbooks only."""
import hashlib
import tempfile
import unittest
from pathlib import Path

from nmdc_profiler.update_engine import stage_update, _write_json_atomic
from v2.launcher import App
from v2.classification_studio import default_studio_config


class ReceivingGuardTests(unittest.TestCase):
    def test_multiple_roots_cannot_silently_scan_first(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            a, b = root / "DATA_A", root / "DATA_B"
            a.mkdir()
            b.mkdir()
            (a / "register.xlsx").write_bytes(b"first")
            (b / "register.xlsx").write_bytes(b"second")
            app = App(root / "workspace", native_host=True)
            try:
                app.mutate_source_roots({"action": "add", "selected_path": str(a)})
                app.mutate_source_roots({"action": "add", "selected_path": str(b)})
                with self.assertRaisesRegex(ValueError, "Multiple enabled source"):
                    app.start(False)
                self.assertEqual(app.approved()["records"], [])
                self.assertNotEqual(app.job["status"], "running")
                self.assertEqual((a / "register.xlsx").read_bytes(), b"first")
                self.assertEqual((b / "register.xlsx").read_bytes(), b"second")
            finally:
                app.invalidate()
                app.lock.close()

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
                with self.assertRaisesRegex(ValueError, "separate empty workspace"):
                    app.start(False)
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
                self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(), source_hash)
            finally:
                app.invalidate()
                app.lock.close()


if __name__ == "__main__":
    unittest.main()
