"""Independent discovery and actual stage must agree on workbook inclusion."""
from pathlib import Path
import tempfile
import unittest
import zipfile

import xlsxwriter

from nmdc_profiler.excel_bridge import load_latest_stage
from nmdc_profiler.runtime_engine import stage_runtime_update
from v2.launcher import App


class SelectionAlignmentTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        self.data = root / "DATA"
        self.folder = self.data / "METHODS"
        self.folder.mkdir(parents=True)
        self.app = App(root / "workspace")
        self.addCleanup(self.app.lock.close)
        self.addCleanup(self.app.invalidate)
        self.app.select({"selected_path": str(self.data)})

    def register(self, name, number):
        path = self.folder / name
        with xlsxwriter.Workbook(str(path)) as book:
            sheet = book.add_worksheet("Procedures")
            sheet.write_row(0, 0, ["Document No.", "Document Title", "Revision", "Event Date"])
            sheet.write_row(1, 0, [number, "Installation procedure", "01", "2026-01-10"])
        return path

    def staged_numbers(self):
        stage_runtime_update(data_dir=self.data, state_dir=self.app.state, config_dir=self.app.config,
                             full_rescan=True, audit_coverage=True)
        return sorted(row["Document No."] for row in load_latest_stage(self.app.state)["records"])

    def test_distinct_same_project_registers_survive_extraction(self):
        self.register("2701_Alpha.xlsx", "2701-PR-001")
        self.register("2701_Beta.xlsx", "2701-PR-002")
        rows = self.app.discover_files()["files"]
        self.assertEqual([(r["project"], r["status"]) for r in rows], [("2701", "READY")] * 2)
        self.assertEqual(self.staged_numbers(), ["2701-PR-001", "2701-PR-002"])

    def test_excluding_latest_never_reactivates_superseded_register(self):
        self.register("2701_Register_Rev1.xlsx", "2701-PR-001")
        self.register("2701_Register_Rev2.xlsx", "2701-PR-002")
        self.app.source_choice({"choices": [{"source": "METHODS/2701_Register_Rev2.xlsx",
                                             "include": False, "note": "Out of scope"}]})
        result = self.app.discover_files()
        self.assertEqual(result["ready"], 0)
        self.assertEqual([r["status"] for r in result["files"]], ["EXCLUDED_SUPERSEDED", "OWNER_EXCLUDED"])
        self.assertEqual(self.staged_numbers(), [])

    def test_binary_formats_are_visible_but_never_ready(self):
        for ext in (".xls", ".xlsb"):
            (self.folder / ("2701_Register" + ext)).write_bytes(b"unsupported")
        result = self.app.discover_files()
        self.assertEqual(result["ready"], 0)
        self.assertEqual(result["unreadable"], 2)
        self.assertTrue(all(not row["included"] for row in result["files"]))

    def test_filesystem_dates_never_select_a_winner(self):
        self.register("2701_Register_Rev1.xlsx", "2701-PR-001")
        latest = self.register("2701_Register_Rev2.xlsx", "2701-PR-002")
        with zipfile.ZipFile(latest) as archive:
            parts = [(name, archive.read(name)) for name in archive.namelist() if name != "docProps/core.xml"]
        with zipfile.ZipFile(latest, "w") as archive:
            for name, data in parts:
                archive.writestr(name, data)
        result = self.app.discover_files()
        self.assertEqual(result["ready"], 0)
        self.assertEqual([r["status"] for r in result["files"]], ["REVIEW_REQUIRED"] * 2)
        self.assertEqual(self.staged_numbers(), [])

    def test_exclusion_is_not_implicit_permission_to_delete(self):
        self.register("2701_Alpha.xlsx","2701-PR-001")
        self.register("2702_Beta.xlsx","2702-PR-002")
        app=self.app
        def scan():
            stage_runtime_update(data_dir=self.data,state_dir=app.state,config_dir=app.config,
                                 full_rescan=True,audit_coverage=True)
            app.settings["requires_rescan"]=False
            return app.proposal()
        first=scan()
        app.save_choices(first)
        app.approve(first)
        app.source_choice({"choices":[{"source":"METHODS/2702_Beta.xlsx","include":False}]})
        proposal=scan()
        removal=next(x for x in proposal["files"] if x["Source File"].endswith("Beta.xlsx"))
        self.assertEqual(removal["Change Type"],"REMOVED")
        self.assertFalse(removal["Accept Update?"])
        self.assertFalse(removal["Eligible For Bulk Accept"])
        app.save_choices(proposal)
        app.approve(proposal)
        self.assertEqual({r["Document No."] for r in app.approved()["records"]},{"2701-PR-001","2702-PR-002"})
        app.set_workflow_mode({"mode":"new"})
        app.select({"selected_path":str(self.data)})
        self.assertEqual(app.discover_files()["ready"],2)
        app.set_workflow_mode({"mode":"update"})
        self.assertEqual(app.discover_files()["ready"],1)
