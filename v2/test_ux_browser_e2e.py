"""Playwright Chromium E2E test covering all 7 RC-NMDC-UX-001 stages, multi-sheet export, and Help/Report modal."""
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path

from playwright.sync_api import sync_playwright, expect

from nmdc_profiler.update_engine import stage_update
from v2.launcher import App, server_for


class UxBrowserE2ETests(unittest.TestCase):
    def test_full_seven_stage_guided_ux_in_chromium(self):
        with tempfile.TemporaryDirectory(prefix="nmdc-ux-e2e-") as tmp, tempfile.TemporaryDirectory(prefix="nmdc-ux-rep-") as reports:
            root = Path(tmp)
            workspace = root / "workspace"
            data = root / "proj" / "DATA"
            data.mkdir(parents=True)
            (data / "register.xlsx").write_bytes(b"synthetic")

            app = App(workspace)
            app.settings["report_parent"] = reports
            app.save_settings()
            app.mutate_source_roots({"action": "add", "selected_path": str(data)})
            stage_update(
                data_dir=data,
                state_dir=app.state,
                processor=lambda path, rel: [{
                    "Event_Key": "E-UI-1", "Global_Document_Key": "D-UI-1", "Revision_Key": "R-UI-1",
                    "Document No.": "UI-0001", "Document Title": "Synthetic browser smoke",
                    "Project No.": "0001", "Source Family": "METHODS", "Revision": "A",
                    "Source File": rel, "Source Sheet": "Register", "Source Row": 2, "Source Cell": "A2",
                    "Event Date": "2026-11-28",
                }],
                initial_flags=[{
                    "level": "REVIEW", "code": "SOURCE_NEW", "source": "register.xlsx",
                    "source_sheet": "Register", "source_row": 2, "source_cell": "A2",
                    "message": "Fixture source review",
                }],
            )
            app.settings["requires_rescan"] = False
            app.save_settings()
            srv = server_for(app)
            t = threading.Thread(target=srv.serve_forever, daemon=True)
            t.start()
            url = f"http://127.0.0.1:{srv.server_port}/#{app.token}"
            try:
                with sync_playwright() as pw:
                    browser = None
                    for kwargs in ({"headless": True}, {"channel": "msedge", "headless": True}):
                        try:
                            browser = pw.chromium.launch(**kwargs)
                            break
                        except Exception:
                            continue
                    if browser is None:
                        self.skipTest("No Playwright Chromium/Edge binary available in this environment")
                    page = browser.new_page(accept_downloads=True)
                    page_errors = []
                    page.on("pageerror", lambda err: page_errors.append(str(err)))
                    page.on("dialog", lambda d: d.accept("Browser saved" if d.type == "prompt" else ""))
                    page.goto(url)

                    # 1. Dashboard + source root grid + workflow mode + collapsible sidebar + Help/Report Issue modal
                    expect(page.locator("#title")).to_have_text("Documents")
                    page.get_by_role("button",name="Manage source folders").click()
                    expect(page.locator("#title")).to_have_text("Source folders")
                    expect(page.get_by_text("AVAILABLE", exact=True)).to_be_visible()
                    # No approved index exists until this proposal is accepted.
                    # Update mode must be inaccessible rather than silently fail.
                    expect(page.get_by_role("button",name="Update Existing Index (incremental from approved snapshot)",exact=True)).to_be_disabled()
                    expect(page.get_by_text("New Search mode active", exact=False)).to_be_visible()
                    # R04: both primary choices must be visible side-by-side on desktop.
                    choices = page.locator(".mode-row .workflow-choice")
                    expect(choices).to_have_count(2)
                    expect(choices.nth(0)).to_have_attribute("aria-pressed", "true")
                    expect(choices.nth(1)).to_have_attribute("aria-pressed", "false")
                    first, second = choices.nth(0).bounding_box(), choices.nth(1).bounding_box()
                    self.assertIsNotNone(first)
                    self.assertIsNotNone(second)
                    self.assertAlmostEqual(first["y"], second["y"], delta=1)
                    self.assertGreaterEqual(second["x"], first["x"] + first["width"])
                    expect(page.locator(".grid .card").filter(has_text="Current job")).not_to_have_class("card faded")
                    expect(page.locator(".grid .card").filter(has_text="Approved documents")).to_have_class("card faded")
                    page.locator("#toggle-sidebar").click()
                    expect(page.locator("body")).to_have_class("sidebar-collapsed")
                    page.locator("#toggle-sidebar").click()

                    page.locator("#help-report").click()
                    page.get_by_placeholder("Short issue title").fill("Chromium E2E support check")
                    page.get_by_placeholder("Describe what happened and what you expected").fill("Verify SUPPORT_REPORTS generation")
                    page.get_by_role("button", name="Preview privacy-redacted report", exact=True).click()
                    page.get_by_role("button", name="Generate Support Report", exact=True).click()
                    expect(page.locator("#notice")).to_contain_text("SUP-0001")
                    self.assertTrue(list(Path(reports).glob("SUPPORT_REPORTS/0001/SUPPORT_REPORT.md")))

                    # 2. Files screen (populated discovery grid + coverage)
                    page.locator("nav").get_by_role("button", name="Update index", exact=True).click()
                    expect(page.locator("#title")).to_have_text("Update index")
                    expect(page.get_by_text("register.xlsx", exact=False).first).to_be_visible()

                    # 3. Review: draft -> reload -> save -> flag report -> approve
                    page.locator("nav").get_by_role("button", name="Review", exact=True).click()
                    note = page.get_by_placeholder("Owner note")
                    note.fill("Retained across reload")
                    expect(page.locator("#notice")).to_contain_text("Draft retained")
                    page.reload()
                    page.locator("nav").get_by_role("button", name="Review", exact=True).click()
                    expect(page.get_by_placeholder("Owner note")).to_have_value("Retained across reload")
                    expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_disabled()
                    page.get_by_role("button", name="Save file choices", exact=True).click()
                    expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_enabled()

                    page.get_by_role("button",name="Extraction Issues & Flags").click()
                    page.locator("label").filter(has_text="SOURCE_NEW").locator("input[type=checkbox]").first.check()
                    page.get_by_role("button", name="Generate parser/mapping fix report", exact=True).click()
                    expect(page.locator("#notice")).to_contain_text("Report created:")
                    page.get_by_role("button", name="Clear decision and comment", exact=True).first.click()
                    page.get_by_role("button", name="Save flag decisions", exact=True).click()
                    expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_enabled()
                    page.get_by_role("button", name="Approve saved choices", exact=True).click()
                    expect(page.get_by_text("No pending proposal", exact=True)).to_be_visible()
                    page.locator("nav").get_by_role("button",name="Source folders",exact=True).click()
                    update=page.get_by_role("button",name="Update Existing Index (incremental from approved snapshot)",exact=True)
                    expect(update).to_be_enabled()
                    page.get_by_role("button",name="New Search (fresh source selection)",exact=True).click()
                    expect(page.get_by_text("New Search mode active",exact=False)).to_be_visible()
                    update.click()
                    expect(page.get_by_text("Update Existing Index mode active",exact=False)).to_be_visible()

                    # 4. Classification Studio 6-stage wizard + Custom Fields
                    page.locator("nav").get_by_role("button", name="Grouping columns", exact=True).click()
                    expect(page.locator("#title")).to_have_text("Grouping columns")
                    expect(page.get_by_text("My columns",exact=True)).to_be_visible()
                    expect(page.get_by_text("Source fields",exact=True)).to_have_count(0)
                    expect(page.get_by_text("Rules & Mappings",exact=True)).to_have_count(0)
                    page.get_by_text("More options",exact=True).click()
                    page.get_by_role("button",name="Advanced columns",exact=True).click()
                    page.get_by_role("button", name="+ Add Classification (6-stage wizard)", exact=True).click()
                    page.get_by_placeholder("Classification name").fill("Work Type")
                    page.get_by_role("button", name="Next →", exact=True).click()
                    page.get_by_role("button", name="Next →", exact=True).click()
                    page.get_by_placeholder("Keywords (comma separated)").fill("Synthetic")
                    page.get_by_placeholder("Assigned value").fill("Smoke Type")
                    page.get_by_role("button",name="Preview rule matches",exact=True).click()
                    expect(page.get_by_text("Counts include overlaps before priority or manual assignment.",exact=True)).to_be_visible()
                    expect(page.locator("[data-rule-match-index=\"0\"]")).to_have_text("1")
                    page.get_by_role("button", name="Next →", exact=True).click()
                    page.get_by_role("button", name="Next →", exact=True).click()
                    page.get_by_role("button", name="Run Live Preview", exact=True).click()
                    expect(page.get_by_text("Matched: 1 / 1", exact=False)).to_be_visible()
                    page.locator("select").filter(has=page.locator("option[value=hierarchy]")).select_option("hierarchy")
                    tree=page.get_by_label("Classification hierarchy")
                    expect(tree).to_be_visible()
                    tree.locator("summary").first.click()
                    tree.get_by_role("button",name="View 1 documents",exact=True).first.click()
                    expect(page.get_by_text("1 of 1 documents",exact=True)).to_be_visible()
                    page.locator("select").filter(has=page.locator("option[value=hierarchy]")).select_option("value")
                    expect(page.get_by_text("Drag selected documents to a value",exact=False)).to_be_visible()
                    page.get_by_role("button", name="Next →", exact=True).click()
                    page.get_by_role("button", name="Finish & Save Classification", exact=True).click()
                    expect(page.locator("#notice")).to_contain_text("Classification saved")

                    page.get_by_role("button",name="← My columns").click()
                    page.get_by_role("button",name="+ Add column").click()
                    page.get_by_label("Column name",exact=True).fill("Browser field")
                    page.get_by_label("Find text 1").fill("Synthetic")
                    page.get_by_label("Group name 1").fill("Browser result")
                    page.get_by_role("button",name="Preview matches").click()
                    expect(page.get_by_text("1 of 1 documents matched",exact=True)).to_be_visible()
                    page.get_by_role("button",name="Save column").click()
                    expect(page.get_by_text("Browser field",exact=True)).to_be_visible()


                    # 5. Results: Browse Consolidated Index + Multi-Sheet XLSX download (with Studio + Custom fields!)
                    page.locator("nav").get_by_role("button", name="Export", exact=True).click()
                    page.get_by_role("button", name="Browse Consolidated Index", exact=True).click()
                    page.locator("#content select").first.select_option("documents")
                    expect(page.get_by_role("cell", name="Browser result", exact=True)).to_be_visible()

                    page.get_by_role("button", name="Generate Multi-Sheet Excel & Exports", exact=True).click()
                    page.get_by_role("button", name="Preview workbook", exact=True).click()
                    expect(page.get_by_text("Documents: 1 · Revisions:", exact=False)).to_be_visible()
                    with page.expect_download() as dl:
                        page.get_by_role("button", name="Save workbook", exact=True).click()
                    out_xlsx = root / "multisheet.xlsx"
                    dl.value.save_as(out_xlsx)
                    with zipfile.ZipFile(out_xlsx) as zf:
                        self.assertIsNone(zf.testzip())
                        self.assertEqual(len([n for n in zf.namelist() if n.startswith("xl/tables/table")]), 3)

                    # 6. History (populated grid) & 7. Settings (6 grouped tabs + dark theme)
                    page.locator("nav").get_by_role("button", name="History", exact=True).click()
                    expect(page.locator("#title")).to_have_text("Activity history")
                    op=page.get_by_label("History operation filter")
                    op.select_option("APPROVED")
                    expect(page.get_by_role("cell",name="APPROVED",exact=True).first).to_be_visible()
                    page.get_by_label("History from date").fill("2099-01-01")
                    expect(page.get_by_text("0 matching operations",exact=True)).to_be_visible()
                    page.get_by_role("button",name="Clear history filters",exact=True).click()
                    expect(page.get_by_role("cell",name="APPROVED",exact=True).first).to_be_visible()

                    page.locator("nav").get_by_role("button", name="Settings", exact=True).click()
                    expect(page.get_by_role("button", name="AI Support & Maintenance", exact=True)).to_be_visible()
                    page.get_by_role("button", name="AI Support & Maintenance", exact=True).click()
                    expect(page.get_by_text("SUP-0001", exact=True)).to_be_visible()
                    page.get_by_role("button", name="General", exact=True).click()
                    page.locator(".card").filter(has=page.get_by_role("heading", name="Appearance", exact=True)).locator("select").first.select_option("dark")
                    expect(page.locator("body")).to_have_class("dark")

                    self.assertEqual(page_errors, [], f"Uncaught JS page errors: {page_errors}")
                    browser.close()
            finally:
                srv.shutdown()
                srv.server_close()
                app.invalidate()
                app.lock.close()


if __name__ == "__main__":
    unittest.main()
