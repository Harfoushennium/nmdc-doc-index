"""Windows CI browser acceptance of the packaged candidate, using a disposable synthetic stage."""

import os, sys, tempfile, subprocess, zipfile, hashlib, json

from pathlib import Path

from playwright.sync_api import sync_playwright, expect

from nmdc_profiler.update_engine import stage_update

from v2.launcher import App


def verify_packaged_ui(exe):
    """The shipped UI must equal the exact source checked out by this build."""
    package=Path(exe).resolve().parent
    manifest=json.loads((package/"manifest.json").read_text(encoding="utf-8"))
    expected_commit=os.environ.get("GITHUB_SHA")
    if expected_commit:
        assert manifest["commit"]==expected_commit, ("Manifest build revision mismatch",manifest["commit"],expected_commit)
    entries={entry["path"]:entry for entry in manifest["files"]}
    source=Path(__file__).resolve().parent
    for name in ("app.js","index.html","style.css","grid.js","desktop_bridge.js"):
        rel="_internal/v2/"+name
        shipped=(package/rel).read_bytes()
        original=(source/name).read_bytes()
        assert shipped==original, ("Stale or incorrect packaged UI asset",name)
        assert hashlib.sha256(shipped).hexdigest()==entries[rel]["sha256"], ("UI asset manifest hash mismatch",name)
    print("Exact packaged UI source/manifest parity PASS:",manifest["commit"])


def test(exe):
    verify_packaged_ui(exe)
    evidence=Path(os.environ.get("NMDC_UI_EVIDENCE_DIR","v2-packaged-ux-evidence")).resolve()
    evidence.mkdir(parents=True,exist_ok=True)
    manifest=json.loads((Path(exe).resolve().parent/"manifest.json").read_text(encoding="utf-8"))
    (evidence/"build.json").write_text(json.dumps({"commit":manifest["commit"],"ui_asset_sha256":manifest["ui_asset_sha256"],"environment":"hosted Windows Edge browser; synthetic records; not physical WebView2 or owner acceptance"},indent=2),encoding="utf-8")
    with tempfile.TemporaryDirectory(prefix="nmdc-ui-") as tmp, tempfile.TemporaryDirectory(prefix="nmdc-reports-") as reports:
        root = Path(tmp); workspace = root / "workspace"; data = root / "DATA"; data.mkdir()
        (data / "register.xlsx").write_bytes(b"synthetic")
        app = App(workspace)
        try:
            app.settings["report_parent"] = reports; app.save_settings()
            app.mutate_source_roots({"action":"add","selected_path":str(data)})
            stage_update(data_dir=data, state_dir=app.state, processor=lambda path, rel: [{
                "Event_Key": "E-UI-1", "Global_Document_Key": "D-UI-1", "Revision_Key": "R-UI-1",
                "Document No.": "UI-0001", "Document Title": "Synthetic browser smoke",
                "Project No.": "0001", "Source Family":"METHODS", "Revision": "A", "Source File": rel, "Source Sheet": "Register",
                "Source Row": 2, "Source Cell": "A2", "Event Date": "2026-11-28"}],
                initial_flags=[{"level": "REVIEW", "code": "SOURCE_NEW", "source": "register.xlsx", "source_sheet": "Register", "source_row": 2, "source_cell": "A2", "message": "Fixture source review"}])
            app.settings["requires_rescan"]=False; app.save_settings()
        finally:
            app.lock.close()

        env = os.environ.copy(); env.pop("PYTHONPATH", None)
        system_root = env.get("SYSTEMROOT", env.get("SystemRoot", env.get("WINDIR", r"C:\Windows")))
        env["PATH"] = os.pathsep.join([str(Path(system_root) / "System32"), system_root])
        proc = subprocess.Popen([str(exe), "--workspace", str(workspace), "--no-browser"], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, env=env)
        try:
            line = proc.stdout.readline()
            assert "http://127.0.0.1:" in line, "Standalone service failed to start"
            url = line[line.index("http://"):].strip()
            with sync_playwright() as pw:
                browser = pw.chromium.launch(channel="msedge", headless=True)
                page = browser.new_page(accept_downloads=True,viewport={"width":1440,"height":1000})
                page_errors=[]
                page.on("pageerror",lambda error:page_errors.append(str(error)))
                def capture(name):
                    page.screenshot(path=str(evidence/(name+".png")),full_page=True,animations="disabled")
                page.on("dialog", lambda dialog: dialog.accept("Browser saved" if dialog.type == "prompt" else ""))
                page.goto(url)
                expect(page.locator("#title")).to_have_text("Documents")
                expect(page.get_by_role("button",name="Manage source folders")).to_be_visible()
                capture("00-welcome")
                page.get_by_role("button",name="Manage source folders").click()
                expect(page.locator("#title")).to_have_text("Source folders")
                expect(page.locator("#build-identity")).to_have_text("Build "+manifest["commit"][:12])
                expect(page.get_by_role("button",name="New Search (fresh source selection)",exact=True)).to_be_visible()
                expect(page.get_by_role("button",name="Update Existing Index (incremental from approved snapshot)",exact=True)).to_be_visible()
                capture("01-dashboard")
                page.locator("#help-report").click()
                expect(page.get_by_text("Optional reviewed evidence and GitHub references",exact=True)).to_be_visible()
                page.get_by_text("Optional reviewed evidence and GitHub references",exact=True).click()
                capture("02-support-report")
                page.get_by_role("button",name="Cancel",exact=True).click()
                page.locator("nav").get_by_role("button",name="Update index",exact=True).click()
                expect(page.locator("#title")).to_have_text("Update index")
                expect(page.get_by_text("register.xlsx",exact=False).first).to_be_visible()
                capture("03-files")

                page.locator("nav").get_by_role("button", name="Review", exact=True).click()
                page.get_by_text("Inspect record differences", exact=True).click()
                expect(page.get_by_text("1 changed records", exact=True)).to_be_visible()
                page.get_by_text("ADDED · EVENT:E-UI-1", exact=True).click()
                expect(page.get_by_text("Register · Row 2", exact=False)).to_be_visible()
                capture("04-review-detail")
                note = page.get_by_placeholder("Owner note")
                expect(note).to_be_visible(); note.fill("Retained across reload")
                expect(page.locator("#notice")).to_contain_text("Draft retained")
                page.reload()
                page.locator("nav").get_by_role("button", name="Review", exact=True).click()
                expect(page.get_by_placeholder("Owner note")).to_have_value("Retained across reload")
                expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_disabled()
                page.get_by_role("button", name="Save file choices", exact=True).click()
                expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_enabled()

                page.get_by_role("button",name="Extraction Issues & Flags").click()
                flag_note = page.get_by_placeholder("Flag owner comment").first
                flag_note.fill("Checked source evidence")
                expect(page.locator("#notice")).to_contain_text("Flag draft retained")
                page.reload()
                page.locator("nav").get_by_role("button", name="Review", exact=True).click()
                page.get_by_role("button",name="Extraction Issues & Flags").click()
                expect(page.get_by_placeholder("Flag owner comment").first).to_have_value("Checked source evidence")
                expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_disabled()
                page.get_by_role("button", name="Save flag decisions", exact=True).click()
                expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_enabled()
                page.locator("label").filter(has_text="SOURCE_NEW").locator("input[type=checkbox]").first.check()
                page.get_by_role("button", name="Generate parser/mapping fix report", exact=True).click()
                expect(page.locator("#notice")).to_contain_text("Report created:")
                assert list(Path(reports).glob("PARSER_FIX_REPORTS/*/PARSER_FIX_REQUEST.json"))
                page.get_by_role("button", name="Clear decision and comment", exact=True).first.click()
                page.get_by_role("button", name="Save flag decisions", exact=True).click()
                expect(page.get_by_role("button", name="Approve saved choices", exact=True)).to_be_enabled()
                page.get_by_role("button", name="Approve saved choices", exact=True).click()
                expect(page.get_by_text("No pending proposal", exact=True)).to_be_visible()

                page.locator("nav").get_by_role("button", name="Documents", exact=True).click()
                expect(page.locator(".doc-number")).to_have_text("UI-0001")
                expect(page.locator(".record")).to_contain_text("Transactions · 1")
                capture("04-approved-register")

                page.locator("nav").get_by_role("button", name="Export", exact=True).click()
                page.get_by_role("button", name="Browse Consolidated Index", exact=True).click()
                expect(page.get_by_text("UI-0001", exact=True)).to_be_visible()
                search = page.get_by_placeholder("Search +AND / -EXCLUDE")
                search.fill("no-match")
                expect(page.get_by_text("0 matching records", exact=True)).to_be_visible()
                search.fill('"UI-0001" -absent')
                expect(page.get_by_text("1 matching records", exact=True)).to_be_visible()
                expect(search).to_be_focused()
                page.get_by_role("button", name="Reset filters", exact=True).click()
                expect(page.get_by_placeholder("Search +AND / -EXCLUDE")).to_have_value("")

                page.locator("nav").get_by_role("button", name="Source folders", exact=True).click()
                expect(page.get_by_text("Approved documents", exact=True)).to_be_visible()
                expect(page.get_by_text("Documents by Source Family", exact=True)).to_be_visible()

                page.locator("nav").get_by_role("button", name="Classification", exact=True).click()
                page.get_by_role("button", name="+ Add Classification (6-stage wizard)", exact=True).click()
                page.get_by_placeholder("Classification name").fill("Package UX regression")
                expect(page.get_by_role("heading",name="Classification Wizard — Step 1 of 6",exact=True)).to_be_visible()
                capture("05-classification-define")
                page.get_by_role("button",name="Next →",exact=True).click()
                expect(page.get_by_role("heading",name="Classification Wizard — Step 2 of 6",exact=True)).to_be_visible()
                capture("06-classification-detection")
                page.get_by_role("button",name="Next →",exact=True).click()
                page.get_by_placeholder("Keywords (comma separated)").fill("Synthetic")
                page.get_by_placeholder("Assigned value").fill("Smoke")
                page.get_by_role("button",name="Preview rule matches",exact=True).click()
                expect(page.get_by_text("Counts include overlaps before priority or manual assignment.",exact=True)).to_be_visible()
                expect(page.locator("[data-rule-match-index=\"0\"]")).to_have_text("1")
                expect(page.get_by_role("heading",name="Classification Wizard — Step 3 of 6",exact=True)).to_be_visible()
                capture("07-classification-rules")
                page.get_by_role("button",name="Next →",exact=True).click()
                expect(page.get_by_role("heading",name="Classification Wizard — Step 4 of 6",exact=True)).to_be_visible()
                capture("08-classification-requirements")
                page.get_by_role("button",name="Next →",exact=True).click()
                page.get_by_role("button",name="Run Live Preview",exact=True).click()
                expect(page.get_by_text("Matched: 1 / 1",exact=False)).to_be_visible()
                page.locator("select").filter(has=page.locator("option[value=hierarchy]")).select_option("hierarchy")
                tree=page.get_by_label("Classification hierarchy")
                expect(tree).to_be_visible()
                tree.locator("summary").first.click()
                tree.get_by_role("button",name="View 1 documents",exact=True).first.click()
                expect(page.get_by_text("1 of 1 documents",exact=True)).to_be_visible()
                expect(page.get_by_role("heading",name="Classification Wizard — Step 5 of 6",exact=True)).to_be_visible()
                capture("09-classification-hierarchy")
                page.locator("select").filter(has=page.locator("option[value=hierarchy]")).select_option("value")
                expect(page.get_by_text("Drag selected documents to a value",exact=False)).to_be_visible()
                expect(page.get_by_role("heading",name="Classification Wizard — Step 5 of 6",exact=True)).to_be_visible()
                capture("10-classification-values")
                page.get_by_role("button",name="Next →",exact=True).click()
                expect(page.get_by_role("heading",name="Classification Wizard — Step 6 of 6",exact=True)).to_be_visible()
                capture("11-classification-output")
                page.get_by_role("button",name="Cancel Wizard",exact=True).click()
                page.get_by_role("button", name="Rules & Mappings", exact=True).click()
                rules = page.locator("table").first
                old_note = rules.locator("tbody tr").first.locator("input").nth(17).input_value()
                rules.locator("tbody tr").first.locator("input").nth(17).fill("Browser saved rule")
                page.get_by_role("button", name="Save rules", exact=True).click()
                expect(page.locator("#notice")).to_contain_text("Rules saved")
                page.reload()
                page.locator("nav").get_by_role("button", name="Classification", exact=True).click()
                page.get_by_role("button", name="Rules & Mappings", exact=True).click()
                expect(page.locator("table").first.locator("tbody tr").first.locator("input").nth(17)).to_have_value("Browser saved rule")
                page.get_by_role("button", name="Config Version History", exact=True).click()
                page.get_by_role("button", name="Restore this configuration", exact=True).first.click()
                page.get_by_role("button", name="Rules & Mappings", exact=True).click()
                expect(page.locator("table").first.locator("tbody tr").first.locator("input").nth(17)).to_have_value(old_note)

                page.get_by_role("button", name="Custom Fields & Keywords", exact=True).click()
                cf = page.locator(".card").filter(has=page.get_by_role("heading", name="Custom Fields & Keywords — derived Document view", exact=True))
                cf.get_by_role("button", name="Add row", exact=True).click()
                cf.locator("tbody tr").first.locator("td").nth(1).locator("input").fill("Browser field")
                km = page.locator(".card").filter(has=page.get_by_role("heading", name="Keyword mappings", exact=True))
                km.get_by_role("button", name="Add row", exact=True).click()
                mapping = km.locator("tbody tr").first
                mapping.locator("td").nth(1).locator("input").fill("Browser field")
                mapping.locator("td").nth(2).locator("input").fill("Synthetic")
                mapping.locator("td").nth(3).locator("input").fill("Browser result")
                page.get_by_role("button", name="Save and apply custom fields", exact=True).click()
                expect(page.locator("#notice")).to_contain_text("Derived fields saved")

                page.locator("nav").get_by_role("button", name="Export", exact=True).click()
                page.get_by_role("button", name="Browse Consolidated Index", exact=True).click()
                page.locator("#content select").first.select_option("documents")
                expect(page.get_by_role("cell", name="Browser result", exact=True)).to_be_visible()
                page.get_by_role("button", name="Save index view", exact=True).click()
                expect(page.locator("#notice")).to_contain_text("Saved index view")

                page.locator("nav").get_by_role("button",name="History",exact=True).click()
                expect(page.locator("#title")).to_have_text("Activity history")
                expect(page.get_by_role("cell",name="APPROVED",exact=True).first).to_be_visible()
                capture("12-history")
                page.locator("nav").get_by_role("button", name="Settings", exact=True).click()
                page.get_by_role("button",name="AI Support & Maintenance",exact=True).click()
                expect(page.get_by_text("Environment Health Diagnostics",exact=False)).to_be_visible()
                capture("13-support-centre")
                page.get_by_role("button",name="General",exact=True).click()
                appearance = page.locator(".card").filter(has=page.get_by_role("heading", name="Appearance", exact=True))
                appearance.locator("select").first.select_option("dark")
                expect(page.locator("body")).to_have_class("dark")
                page.reload()
                expect(page.locator("body")).to_have_class("dark")

                page.locator("nav").get_by_role("button", name="Export", exact=True).click()
                page.get_by_role("button", name="Generate Multi-Sheet Excel & Exports", exact=True).click()
                generate = page.get_by_role("button", name="3. Generate & Save", exact=True)
                expect(generate).to_be_disabled()
                page.get_by_role("button", name="2. Preview selected output", exact=True).click()
                expect(generate).to_be_enabled()
                capture("14-excel-preview")
                with page.expect_download() as ms_dl:
                    generate.click()
                ms_path = root / "multisheet.xlsx"; ms_dl.value.save_as(ms_path)
                with zipfile.ZipFile(ms_path) as z:
                    assert z.testzip() is None and len([n for n in z.namelist() if n.startswith("xl/tables/table")]) == 3

                page.get_by_text("Export a filtered table instead",exact=True).click()
                with page.expect_download() as download:
                    page.get_by_role("button", name="Download XLSX", exact=True).click()
                path = root / "export.xlsx"; download.value.save_as(path)
                with zipfile.ZipFile(path) as z:
                    assert z.testzip() is None and "xl/tables/table1.xml" in z.namelist()

                page.get_by_role("button", name="Exit application", exact=True).click()
                expect(page.get_by_text("Application closed.", exact=True)).to_be_visible()
                assert not page_errors,page_errors
                browser.close()
            assert proc.wait(timeout=15) == 0
            print("Packaged browser interaction PASS: draft/reload/save/approve/index/multisheet-export/exit")
        finally:
            if proc.poll() is None:
                proc.terminate(); proc.wait(timeout=10)


if __name__ == "__main__":
    test(sys.argv[1])
