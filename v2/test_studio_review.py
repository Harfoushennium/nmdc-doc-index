"""Regression coverage for the draft classification review experience."""
import shutil
import tempfile
import threading
import unittest
from pathlib import Path

from playwright.sync_api import expect, sync_playwright

from nmdc_profiler.update_engine import stage_update
from v2.classification_studio import default_studio_config, evaluate_field, evaluate_with_dependencies, with_draft_field
from v2.launcher import App, server_for


class StudioReviewTests(unittest.TestCase):
    def test_preview_preserves_sibling_order_and_existing_decision(self):
        first = {"id": "a", "name": "Owner note", "method": "manual"}
        second = {"id": "b", "name": "Other info", "method": "direct"}
        st = dict(default_studio_config(), fields=[first, second])
        docs = [{"Global_Document_Key": "D1", "Document Title": "Platform"}]
        fp = evaluate_with_dependencies(docs, first, st)["rows"][0]["fingerprint"]
        st["decisions"]["a"] = {"D1": {"action": "assign", "reason": "checked", "value": "A", "fingerprint": fp}}
        modified = dict(first, heading="Changed heading")
        preview = with_draft_field(st, modified)
        self.assertEqual(preview["fields"], [modified, second])
        self.assertEqual(st["fields"], [first, second])
        self.assertEqual(evaluate_with_dependencies(docs, modified, preview)["rows"][0]["value"], "A")
        self.assertEqual(len(with_draft_field(st, dict(first, id="c"))["fields"]), 3)

    def test_conflict_and_stale_decision_count_one_blocking_document(self):
        condition = {"field": "Document Title", "terms": ["platform"]}
        field = {"id": "c", "name": "Asset", "method": "conditional_rules",
                 "rules": [{"conditions": [condition], "assigned_value": x} for x in ("A", "B")]}
        docs = [{"Global_Document_Key": "D1", "Document Title": "Platform"}]
        config = {"decisions": {"c": {"D1": {"action": "assign", "value": "X", "fingerprint": "old"}}}}
        result = evaluate_field(docs, field, config)
        self.assertEqual((result["conflicts"], result["stale_decisions"], result["blocking_count"]), (1, 1, 1))

    def test_review_filter_edit_terms_remove_and_restore(self):
        with tempfile.TemporaryDirectory() as tmp, sync_playwright() as pw:
            browser = None
            for path in (shutil.which("chromium"), shutil.which("msedge"), None):
                try:
                    browser = pw.chromium.launch(executable_path=path)
                    break
                except Exception:
                    continue
            if browser is None:
                self.skipTest("Chromium unavailable")
            root = Path(tmp)
            app = App(root / "workspace")
            data = root / "DATA"
            data.mkdir()
            (data / "file.xlsx").write_bytes(b"synthetic")
            stage_update(data_dir=data, state_dir=app.state, processor=lambda path, rel: [
                {"Global_Document_Key": "D"+str(i), "Event_Key": "E"+str(i), "Revision_Key": "R"+str(i),
                 "Document No.": "Doc-"+str(i), "Document Title": title, "Source File": rel,
                 "Project No.": "1234", "Source Family": "TECH", "Source Sheet": "Sheet", "Source Row": i+2}
                for i, title in enumerate(["Platform", "Pipeline"])])
            field = {"id": "class", "method": "conditional_rules", "requirement": "required", "name": "Work scope",
                     "rules": [{"assigned_value": "Line", "conditions": [
                         {"operator": "CONTAINS_ANY", "field": "Document Title", "terms": ["Pipeline"]}]}]}
            app.save_classification_studio(dict(default_studio_config(), fields=[field]))
            server = server_for(app)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                page = browser.new_page()
                page.set_default_timeout(5000)
                page.on("dialog", lambda dialog: dialog.accept())
                page.goto(f"http://127.0.0.1:{server.server_port}/#{app.token}")
                def click(name):
                    page.get_by_role("button", name=name, exact=True).click()
                page.locator("nav [data-page=Classification]").click()
                click("Edit Work scope")
                expect(page.get_by_label("Work scope resolved documents")).to_have_attribute("value", "1")
                click("Review values")
                click("Blocking only (1)")
                expect(page.get_by_text("1 of 2 documents", exact=True)).to_be_visible()
                expect(page.get_by_role("cell", name="Platform", exact=True)).to_be_visible()
                click("Show all")
                expect(page.get_by_text("2 of 2 documents", exact=True)).to_be_visible()
                click("3. Configure")
                page.get_by_placeholder("Keywords (comma separated)").fill("Pipeline;Lay barge,Pipeline")
                click("Remove term Lay barge")
                expect(page.get_by_placeholder("Keywords (comma separated)")).to_have_value("Pipeline")
                click("Cancel Wizard")
                click("Remove field")
                click("Undo removal")
                expect(page.get_by_label("Work scope resolved documents")).to_have_attribute("value", "1")
                self.assertEqual(app.classification_studio_config()["fields"], [field])
            finally:
                browser.close()
                server.shutdown()
                thread.join()
                server.server_close()
