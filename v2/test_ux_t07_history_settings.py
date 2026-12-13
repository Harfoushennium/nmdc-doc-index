"""T07 (#63) acceptance tests: compact history, snapshot comparison, cache rebuild, and backup retention safety."""
import hashlib
import tempfile
import unittest
from pathlib import Path

from nmdc_profiler.update_engine import stage_update
from v2.launcher import App


class UxT07HistoryAndSettingsTests(unittest.TestCase):
    def test_history_compare_cache_rebuild_and_controlled_reset(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data = root / "proj" / "DATA"
            data.mkdir(parents=True)
            src = data / "reg.xlsx"
            src.write_bytes(b"v1")
            app = App(root / "ws")
            try:
                # Snapshot 1
                s1 = stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=lambda p, rel: [{
                        "Event_Key": "E1", "Global_Document_Key": "P1|D1", "Revision_Key": "P1|D1|00",
                        "Project No.": "0001", "Source Family": "METHODS", "Document No.": "D1",
                        "Document Title": "Doc 1", "Revision": "00", "Event Date": "2026-11-01",
                        "Event Status": "IFR", "Source File": rel, "Source Sheet": "S1", "Source Row": 2, "Source Cell": "A2",
                    }],
                )
                p1 = app.proposal()
                d1 = app.draft_choices({"run": p1["run"], "files": p1["files"], "draft_version": 0})
                app.save_choices({"run": p1["run"], "files": p1["files"], "draft_version": d1["draft_version"]})
                app.approve({"run": p1["run"]})

                # Snapshot 2 (D1 revised to 01, D2 added)
                src.write_bytes(b"v2")
                s2 = stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=lambda p, rel: [
                        {
                            "Event_Key": "E1", "Global_Document_Key": "P1|D1", "Revision_Key": "P1|D1|01",
                            "Project No.": "0001", "Source Family": "METHODS", "Document No.": "D1",
                            "Document Title": "Doc 1", "Revision": "01", "Event Date": "2026-11-10",
                            "Event Status": "IFC", "Source File": rel, "Source Sheet": "S1", "Source Row": 2, "Source Cell": "A2",
                        },
                        {
                            "Event_Key": "E2", "Global_Document_Key": "P1|D2", "Revision_Key": "P1|D2|00",
                            "Project No.": "0001", "Source Family": "TECH", "Document No.": "D2",
                            "Document Title": "Doc 2", "Revision": "00", "Event Date": "2026-11-12",
                            "Event Status": "IFA", "Source File": rel, "Source Sheet": "S1", "Source Row": 3, "Source Cell": "A3",
                        },
                    ],
                )
                p2 = app.proposal()
                d2 = app.draft_choices({"run": p2["run"], "files": p2["files"], "draft_version": 0})
                app.save_choices({"run": p2["run"], "files": p2["files"], "draft_version": d2["draft_version"]})
                app.approve({"run": p2["run"]})

                # History entries include dense fields
                hist = app.history_entries()
                self.assertGreaterEqual(len(hist), 2)
                for h in hist:
                    self.assertIn("operation", h)
                    self.assertIn("status", h)

                # Snapshot comparison
                cmp = app.compare_snapshots(s1["run_id"], s2["run_id"])
                self.assertEqual(cmp["added_documents"], 1)
                self.assertEqual(cmp["changed_documents"], 1)
                self.assertEqual(cmp["removed_documents"], 0)
                self.assertEqual(cmp["events_delta"], 1)

                # Recover an earlier snapshot as a NEW version, retaining both originals.
                old_bytes=(app.state/"approved"/"versions"/s1["run_id"]/"records.jsonl").read_bytes()
                restored=app.restore_snapshot({"run_id":s1["run_id"],"confirm":"RESTORE"})
                self.assertNotIn(restored["run_id"],(s1["run_id"],s2["run_id"]))
                self.assertEqual(len(app.approved()["records"]),1)
                self.assertEqual((app.state/"approved"/"versions"/s1["run_id"]/"records.jsonl").read_bytes(),old_bytes)
                self.assertTrue((app.state/"approved"/"versions"/s2["run_id"]/"records.jsonl").is_file())
                self.assertTrue(Path(restored["backup"]).is_file())
                app.restore_snapshot({"run_id":s2["run_id"],"confirm":"RESTORE"})
                # Cache rebuild preserves approved records and source files
                src_sha = hashlib.sha256(src.read_bytes()).hexdigest()
                rebuilt = app.rebuild_cache()
                self.assertEqual(rebuilt["status"], "rebuilt")
                self.assertEqual(rebuilt["events"], 2)
                self.assertEqual(hashlib.sha256(src.read_bytes()).hexdigest(), src_sha)

                # Backup retention keeps at least 1 verified archive
                app.settings["backup_retention"] = 1
                app.save_settings()
                app.backup("B1")
                app.backup("B2")
                listed = app.list_backups()
                self.assertEqual(len(listed["backups"]), 1)

                # Controlled reset archives before clearing and preserves settings/rules/history
                res = app.reset({"confirm": "RESET"})
                self.assertEqual(res["decision"], "RESET")
                self.assertTrue(Path(res["backup"]).is_file())
                self.assertEqual(app.approved()["records"], [])
                self.assertTrue((app.config / "classification_rules.csv").is_file())
                self.assertGreaterEqual(len(app.history_entries()), 3)
            finally:
                app.invalidate()
                app.lock.close()


if __name__ == "__main__":
    unittest.main()
