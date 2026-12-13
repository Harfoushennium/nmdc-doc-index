"""Verify file selection, review impact and evidence against real staged events."""
import shutil
import tempfile
import threading
import unittest
from pathlib import Path

import xlsxwriter
from playwright.sync_api import expect, sync_playwright

from nmdc_profiler.update_engine import stage_update
from v2.launcher import App, server_for


class ReviewImpactTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        self.data = root / "DATA"
        self.data.mkdir()
        self.app = App(root / "workspace")
        self.addCleanup(self.app.lock.close)
        self.addCleanup(self.app.invalidate)
        self.app.mutate_source_roots({"action": "add", "selected_path": str(self.data)})
        self.write("A.xlsx", "original")
        self.write("B.xlsx", "original")
        self.stage()
        proposal = self.app.proposal()
        self.app.save_choices(proposal)
        self.app.approve({"run": proposal["run"]})
        self.write("A.xlsx", "changed")
        self.write("B.xlsx", "changed")
        self.stage(changed=True)

    def write(self, name, value):
        with xlsxwriter.Workbook(self.data / name) as wb:
            wb.add_worksheet("Register").write("A1", value)

    def stage(self, changed=False):
        def processor(_, rel):
            groups = ["METHODS", "TECH"] if not changed else ["TECH"]
            return [{"Source File": rel, "Source Family": group, "Event_Key": rel + group,
                     "Project No.": "0101", "Document No.": rel, "Source Sheet": "Register",
                     "Revision": "B" if changed else "A", "Source Row": 2 + i, "Source Cell": "A2"}
                    for i, group in enumerate(groups)]

        stage_update(data_dir=self.data, state_dir=self.app.state, processor=processor)
        self.app.settings["requires_rescan"] = False
        self.app.save_settings()

    def test_event_totals_do_not_confuse_changed_rows_with_all_events(self):
        files = self.app.proposal(include_counts=True)["files"]
        self.assertEqual(len(files), 2)
        for row in files:
            self.assertEqual(row["Prior events"], 2)
            self.assertEqual(row["Proposed events"], 1)
            self.assertEqual(row["Prior events by group"], {"METHODS": 1, "TECH": 1})
            self.assertEqual(row["Proposed events by group"], {"TECH": 1})
        self.assertNotIn("Prior events", self.app.proposal()["files"][0])

    def test_filters_and_deferred_impact(self):
        self.app.add_manual_extraction_issue({"source_file": "B.xlsx", "worksheet": "Register",
            "location": "A4", "expected": "A revision", "actual": "No row"})
        with sync_playwright() as pw:
            browser = None
            for args in ({"executable_path": shutil.which("chromium")}, {}, {"channel": "msedge"}):
                try:
                    browser = pw.chromium.launch(**args)
                    break
                except Exception:
                    continue
            if not browser:
                self.skipTest("Chromium or Edge unavailable")
            srv = server_for(self.app)
            thread = threading.Thread(target=srv.serve_forever, daemon=True)
            thread.start()
            try:
                page = browser.new_page()
                page.set_default_timeout(5000)
                errors = []
                page.on("pageerror", lambda err: errors.append(str(err)))
                page.goto(f"http://127.0.0.1:{srv.server_port}/#{self.app.token}")
                page.locator("nav [data-page=Files]").click()
                page.get_by_label("Filter discovered workbooks").fill("A.xlsx")
                page.get_by_role("button", name="Clear visible").click()
                expect(page.get_by_role("button", name="Incremental scan")).to_be_disabled()
                page.get_by_label("Filter discovered workbooks").fill("B.xlsx")
                expect(page.get_by_label("Include row", exact=False)).to_be_checked()
                page.get_by_role("button", name="Undo", exact=True).click()
                expect(page.get_by_role("button", name="Incremental scan")).to_be_enabled()
                page.locator("nav [data-page=Review]").click()
                page.get_by_text("Affected events by main group").click()
                expect(page.get_by_role("row").filter(has_text="METHODS").get_by_role("cell")).to_have_text(
                    ["METHODS", "2", "0", "1"])
                page.get_by_label("Filter file decisions").select_option("blocked")
                expect(page.get_by_label("Accept update B.xlsx")).to_be_disabled()
                page.get_by_label("Owner note for B.xlsx").fill("Keep prior version")
                expect(page.locator("#notice")).to_contain_text("Draft retained")
                page.get_by_role("button", name="Save file choices").click()
                expect(page.get_by_role("button", name="Approve saved choices")).to_be_enabled()
                page.get_by_role("button", name="Extraction Issues & Flags").click()
                page.get_by_label("Filter by issue cause").select_option("MANUAL_EXTRACTION_ISSUE")
                expect(page.get_by_text("Expected: A revision · Actual: No row", exact=False)).to_be_visible()
                self.assertEqual(errors, [])
                self.assertEqual(len(self.app.approved()["records"]), 4)
            finally:
                browser.close()
                srv.shutdown()
                srv.server_close()
                thread.join()
