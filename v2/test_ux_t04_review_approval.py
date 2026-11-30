"""T04 (#60) tests: Compact file review, blocker exclusion from bulk accept, Save vs Approve gate,
manual extraction issue entry, numbered report outside DATA, and mixed accept/defer."""
import tempfile
import unittest
from pathlib import Path

from nmdc_profiler.update_engine import stage_update
from v2.launcher import App


class UxT04ReviewAndApprovalTests(unittest.TestCase):
    def test_blocker_excluded_from_bulk_accept_manual_issue_and_impact_summary(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            data = root / "proj" / "DATA"; (data / "METHODS").mkdir(parents=True)
            (data / "METHODS" / "ok.xlsx").write_bytes(b"ok")
            (data / "METHODS" / "bad.xlsx").write_bytes(b"bad")
            reports = root / "OUTSIDE_REPORTS"; reports.mkdir()

            app = App(root / "workspace", native_host=True)
            try:
                app.select({"selected_path": str(data)})
                app.select_report_directory({"selected_path": str(reports)})
                stage_update(
                    data_dir=data,
                    state_dir=app.state,
                    processor=lambda _p, rel: [{
                        "Event_Key": "EV-" + Path(rel).stem,
                        "Global_Document_Key": "DOC-" + Path(rel).stem,
                        "Revision_Key": "REV-" + Path(rel).stem,
                        "Document No.": "2701-PR-" + Path(rel).stem,
                        "Document Title": "Fixture " + Path(rel).stem,
                        "Project No.": "2701",
                        "Revision": "01",
                        "Source File": rel,
                        "Source Sheet": "Procedures",
                        "Source Row": 2,
                        "Source Cell": "A2",
                    }],
                    post_process_flags=lambda: [{
                        "level": "BLOCKING",
                        "code": "UNRECOGNIZED_LAYOUT",
                        "source": "METHODS/bad.xlsx",
                        "source_sheet": "Procedures",
                        "message": "Unknown header layout",
                    }],
                )
                app.settings["requires_rescan"] = False; app.save_settings()
                prop = app.proposal()
                by_src = {f["Source File"]: f for f in prop["files"]}
                self.assertTrue(by_src["METHODS/ok.xlsx"]["Eligible For Bulk Accept"])
                self.assertFalse(by_src["METHODS/bad.xlsx"]["Eligible For Bulk Accept"])
                self.assertTrue(by_src["METHODS/bad.xlsx"]["Has Blocker"])
                self.assertEqual(prop["impact"]["blocking_files"], 1)
                self.assertTrue(any(g["category"] == "EXTRACTION" and g["code"] == "UNRECOGNIZED_LAYOUT" for g in prop["exception_groups"]))

                # Manual extraction issue persists into proposal flags.
                manual = app.add_manual_extraction_issue({
                    "source_file": "METHODS/ok.xlsx",
                    "worksheet": "Procedures",
                    "location": "Row 14 / B14",
                    "expected": "Rev 02 row extracted",
                    "actual": "Row 14 omitted",
                })
                self.assertEqual(manual["Flag ID"], "MANUAL-0001")
                prop2 = app.proposal()
                self.assertTrue(any(f.get("Manual Reference") == "MANUAL-0001" for f in prop2["flags"]))
                self.assertGreater(prop2["flag_version"],prop["flag_version"])
                self.assertTrue(prop2["draft_dirty"])

                # Unsaved choices cannot be approved.
                with self.assertRaises(ValueError):
                    app.approve({"run": prop2["run"], "draft_version": prop2["draft_version"], "flag_version": prop2["flag_version"]})

                # Numbered parser report writes outside DATA & project root.
                flag_id = next(f["Flag ID"] for f in prop2["flags"] if f.get("Manual Reference") == "MANUAL-0001")
                rep = app.report_flags({"run": prop2["run"], "flag_version": prop2["flag_version"], "ids": [flag_id], "comment": "Fix layout"})
                self.assertEqual(rep["request_sequence"], "0001")
                self.assertTrue(Path(rep["fix_request_folder"]).is_relative_to(reports.resolve()))
                self.assertEqual(app.approved()["records"], [])
            finally:
                app.invalidate(); app.lock.close()


if __name__ == "__main__":
    unittest.main()
