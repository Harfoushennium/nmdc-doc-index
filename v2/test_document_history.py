"""Exercise the real approved index, with reused document numbers and paged events."""
import tempfile
import threading
import unittest
from pathlib import Path

from playwright.sync_api import sync_playwright, expect
from nmdc_profiler.update_engine import stage_update
from v2.launcher import App, server_for


class DocumentHistoryTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        root = Path(folder.name)
        data = root / "DATA"
        data.mkdir()
        (data / "register.xlsx").write_bytes(b"synthetic")
        self.app = app = App(root / "workspace")
        self.addCleanup(app.lock.close)
        self.addCleanup(app.invalidate)
        events = []
        for i in range(102):
            project = "0001" if i < 101 else "0002"
            rev = "01" if i < 100 else "02"
            events.append({
                "Global_Document_Key": "D" + project,
                "Revision_Key": "D" + project + "|" + rev,
                "Revision": rev, "Event_Key": f"E{i}", "Project No.": project,
                "Event Date": "2026-01-" + rev, "Event Reference": f"Ref-{i}",
                "Document No.": "SAME-123", "Document Title": "Index " + project,
                "Source File": "register.xlsx", "Source Sheet": "Register", "Source Row": i+2,
            })
        stage_update(data_dir=data, state_dir=app.state, processor=lambda p, rel: events)
        proposal = app.proposal()
        app.save_choices(proposal)
        app.approve(proposal)
        self.run_id = app.approved()["run_id"]

    def test_snapshot_identity_and_paging(self):
        history = self.app.document_history
        doc = history(self.run_id, revision="D0001|01")
        self.assertEqual(doc["count"], 101)
        self.assertEqual(doc["document"]["Latest Revision"], "02")
        self.assertEqual(len(doc["events"]), 100)
        last = history(self.run_id, "D0001", page=1)
        events = doc["events"] + last["events"]
        self.assertEqual({row["Event_Key"] for row in events}, {f"E{i}" for i in range(101)})
        for kwargs in ({"page": 2}, {"selected": "D0002|02"}, {"revision": "D0002|02"}):
            with self.assertRaises(ValueError):
                history(self.run_id, "D0001", **kwargs)
        with self.assertRaises(ValueError):
            history("old", "D0001")

    def test_browse_filtered_record_and_open_all_history(self):
        server = server_for(self.app)
        self.addCleanup(server.server_close)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(server.shutdown)
        with sync_playwright() as pw:
            for options in ({}, {"channel": "msedge"}):
                try:
                    browser = pw.chromium.launch(headless=True, **options)
                    break
                except Exception:
                    continue
            else:
                self.skipTest("No Chromium or Edge installed")
            page = browser.new_page()
            page.goto(f"http://127.0.0.1:{server.server_port}/#{self.app.token}")
            expect(page.locator("#title")).to_have_text("Documents")
            expect(page.locator(".doc-number")).to_have_count(2)
            page.get_by_label("All projects").select_option("0001")
            expect(page.locator(".doc-number")).to_have_count(1)
            expect(page.locator(".rev")).to_have_text("02")
            page.locator(".record").get_by_role("button",name="01",exact=True).click()
            expect(page.locator(".record")).to_contain_text("Transactions · 100")
            page.locator(".record").get_by_role("button",name="All",exact=True).click()
            expect(page.locator(".record")).to_contain_text("Transactions · 101")
            expect(page.locator(".revision-list button")).to_have_count(3)
            page.get_by_label("Find a document").fill("absent")
            expect(page.get_by_text("No matching documents")).to_be_visible()
            page.get_by_label("Find a document").fill("SAME-123")
            expect(page.locator(".doc-number")).to_have_count(1)
            page.get_by_role("button",name="Full history").click()
            expect(page.get_by_role("dialog")).to_contain_text("101 transactions")
            page.keyboard.press("Escape")
            page.locator('nav [data-page="Results"]').click()
            page.get_by_role("button", name="Browse Consolidated Index").click()
            search = page.get_by_placeholder("Search +AND / -EXCLUDE")
            search.fill('"Ref-100"')
            expect(page.get_by_text("1 matching records", exact=True)).to_be_visible()
            page.locator("#results tbody").get_by_role("button", name="History").click()
            dialog = page.get_by_role("dialog", name="Document history")
            expect(dialog.get_by_text("Transactions 1–100 of 101")).to_be_visible()
            dialog.get_by_role("button", name="Next transactions").click()
            expect(dialog.get_by_text("Transactions 101–101 of 101")).to_be_visible()
            dialog.get_by_role("button", name="02", exact=True).click()
            expect(dialog.get_by_text("Transactions 1–1 of 1", exact=True)).to_be_visible()
            expect(dialog.get_by_text("Ref-100", exact=True)).to_be_visible()
            page.keyboard.press("Escape")
            expect(dialog).to_have_count(0)
            expect(search).to_have_value('"Ref-100"')
            browser.close()
