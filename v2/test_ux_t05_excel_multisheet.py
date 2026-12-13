"""T05 (#61) acceptance tests: multi-sheet macro-free Excel, semantic revisions, and capacity planner."""
import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from v2 import excel_multisheet
from v2.launcher import App, excel_target
from nmdc_profiler.update_engine import stage_update


def _sample_events():
    return [
        {
            "Event_Key": "E1",
            "Global_Document_Key": "P001|DOC-001",
            "Revision_Key": "P001|DOC-001|00",
            "Project No.": "0001",
            "Source Family": "METHODS",
            "Discipline": "Marine",
            "Category": "Procedure",
            "Subcategory": "Installation",
            "Document No.": "0001-DOC",
            "Document Title": "=1+1 Unsafe Formula",
            "Company Document No.": "0042",
            "Revision": "00",
            "Event Date": "1899-12-30",
            "Event Status": "IFR",
            "Document Link": "https://example.invalid/doc-r00.pdf",
            "Original_Hyperlink_Target": "https://example.invalid/doc-r00.pdf",
            "Source File": "0001_register.xlsx",
            "Source Sheet": "Procedures",
            "Source Row": 2,
            "Source Cell": "A2",
            "Source Workbook Path": r"C:\DATA\0001_register.xlsx",
        },
        {
            "Event_Key": "E2",
            "Global_Document_Key": "P001|DOC-001",
            "Revision_Key": "P001|DOC-001|01",
            "Project No.": "0001",
            "Source Family": "METHODS",
            "Discipline": "Marine",
            "Category": "Procedure",
            "Subcategory": "Installation",
            "Document No.": "0001-DOC",
            "Document Title": "Updated Procedure",
            "Company Document No.": "0042",
            "Revision": "01",
            "Event Date": "2026-11-28",
            "Event Status": "IFC",
            "Document Link": "https://example.invalid/doc-r01.pdf",
            "Original_Hyperlink_Target": "https://example.invalid/doc-r01.pdf",
            "Source File": "0001_register.xlsx",
            "Source Sheet": "Procedures",
            "Source Row": 3,
            "Source Cell": "A3",
            "Source Workbook Path": r"C:\DATA\0001_register.xlsx",
        },
        {
            "Event_Key": "E3",
            "Global_Document_Key": "P002|DOC-002",
            "Revision_Key": "P002|DOC-002|A",
            "Project No.": "0002",
            "Source Family": "TECH",
            "Discipline": "Engineering",
            "Category": "Calculation",
            "Subcategory": "Structural",
            "Document No.": "0002-CAL",
            "Document Title": "Mixed Rev Test",
            "Company Document No.": "0099",
            "Revision": "A",
            "Event Date": "2026-10-01",
            "Event Status": "IFA",
            "Document Link": "",
            "Original_Hyperlink_Target": "",
            "Source File": "0002_register.xlsx",
            "Source Sheet": "Tech",
            "Source Row": 2,
            "Source Cell": "A2",
            "Source Workbook Path": r"C:\DATA\0002_register.xlsx",
        },
        {
            "Event_Key": "E4",
            "Global_Document_Key": "P002|DOC-002",
            "Revision_Key": "P002|DOC-002|01",
            "Project No.": "0002",
            "Source Family": "TECH",
            "Discipline": "Engineering",
            "Category": "Calculation",
            "Subcategory": "Structural",
            "Document No.": "0002-CAL",
            "Document Title": "Mixed Rev Test",
            "Company Document No.": "0099",
            "Revision": "01",
            "Event Date": "2026-11-15",
            "Event Status": "IFC",
            "Document Link": "",
            "Original_Hyperlink_Target": "",
            "Source File": "0002_register.xlsx",
            "Source Sheet": "Tech",
            "Source Row": 3,
            "Source Cell": "A3",
            "Source Workbook Path": r"C:\DATA\0002_register.xlsx",
        },
    ]


class UxT05ExcelMultisheetTests(unittest.TestCase):
    def test_unlabelled_revision_and_zero_keep_both_histories(self):
        for token in ("0", "00", 0, "A"):
            with self.subTest(revision=token):
                base = _sample_events()[0]
                blank = dict(base, Revision="", Revision_Key="blank", Event_Key="prior", **{"Event Date": "2026-02-10"})
                labelled = dict(base, Revision=token, **{"Event Date": "2026-01-10"})
                for events in ([blank, labelled], [labelled, blank]):
                    data = excel_multisheet.normalize_multisheet_datasets(events)
                    self.assertEqual(data["index_rows"][0]["Latest Revision"], token)
                    self.assertEqual(len(data["revision_rows"]), 2)
                    self.assertEqual(len(data["transaction_rows"]), 2)
                    self.assertEqual(data["ambiguity_flags"][0]["code"], "AMBIGUOUS_REVISION_ORDER")

    def test_multisheet_tables_explorer_zero_rows_and_revision_semantics(self):
        ds = excel_multisheet.normalize_multisheet_datasets(_sample_events())
        self.assertEqual(len(ds["index_rows"]), 2)
        self.assertEqual(len(ds["revision_rows"]), 4)
        self.assertEqual(len(ds["transaction_rows"]), 4)

        by_doc = {r["Global_Document_Key"]: r for r in ds["index_rows"]}
        self.assertEqual(by_doc["P001|DOC-001"]["Latest Revision"], "01")
        # Mixed A vs 01 should be flagged as AMBIGUOUS_REVISION_ORDER and ordered by verified date.
        self.assertEqual(by_doc["P002|DOC-002"]["Latest Revision"], "01")
        self.assertTrue(any(f["code"] == "AMBIGUOUS_REVISION_ORDER" for f in ds["ambiguity_flags"]))

        wb_bytes = excel_multisheet.build_multisheet_workbook(ds, target_fn=excel_target, include_explorer=True)
        with zipfile.ZipFile(io.BytesIO(wb_bytes)) as zf:
            self.assertIsNone(zf.testzip())
            names = set(zf.namelist())
            self.assertFalse(any("vbaProject" in n for n in names))
            wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
            for sheet in ("INDEX", "REVISION HISTORY", "TRANSACTION HISTORY", "DOCUMENT EXPLORER"):
                self.assertIn(sheet, wb_xml)
            tables = {zf.read(n).decode("utf-8") for n in names if n.startswith("xl/tables/table")}
            joined = "\n".join(tables)
            for tname in ("NMDC_INDEX", "NMDC_REVISION_HISTORY", "NMDC_TRANSACTION_HISTORY"):
                self.assertIn(tname, joined)
            # Formula neutralization on data sheets (sheet1..sheet3 must have zero <f> tags).
            for idx in (1, 2, 3):
                self.assertNotIn(b"<f>", zf.read(f"xl/worksheets/sheet{idx}.xml"))
            # Explorer sheet (sheet4) has live lookup formula and fallback values.
            explorer=zf.read("xl/worksheets/sheet4.xml")
            self.assertIn(b"<f>", explorer)
            self.assertEqual(explorer.count(b"FILTER("),2)
            self.assertIn(b"NMDC_DOCUMENT_KEYS",explorer)
            self.assertIn("NMDC_DOCUMENT_KEYS",wb_xml)
            self.assertIn(b"REVISION HISTORY",explorer)
            self.assertIn(b"TRANSACTION HISTORY",explorer)

        # Zero-row workbook must still produce 3 valid native Excel tables.
        empty_ds = excel_multisheet.normalize_multisheet_datasets([])
        empty_wb = excel_multisheet.build_multisheet_workbook(empty_ds, target_fn=excel_target)
        with zipfile.ZipFile(io.BytesIO(empty_wb)) as zf:
            self.assertIsNone(zf.testzip())
            self.assertEqual(len([n for n in zf.namelist() if n.startswith("xl/tables/table")]), 3)

    def test_capacity_preflight_and_partitioned_export_with_master_directory(self):
        ds = excel_multisheet.normalize_multisheet_datasets(_sample_events())
        preflight = excel_multisheet.capacity_preflight(ds, target_fn=excel_target, row_limit=2, link_limit=100)
        self.assertFalse(preflight["fits_single_workbook"])
        self.assertTrue(preflight["requires_partition"])
        self.assertTrue(preflight["requires_owner_consent"])

        # Refuses partition without explicit owner consent.
        with self.assertRaises(ValueError):
            excel_multisheet.partition_multisheet_export(ds, target_fn=excel_target, row_limit=2, owner_confirmed=False)

        zip_bytes = excel_multisheet.partition_multisheet_export(
            ds, target_fn=excel_target, snapshot_id="SNAP-001", row_limit=2, owner_confirmed=True
        )
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            self.assertIsNone(zf.testzip())
            self.assertIn("NMDC_MASTER_DIRECTORY.xlsx", zf.namelist())
            self.assertIn("manifest.json", zf.namelist())
            manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
            self.assertEqual(manifest["snapshot_id"], "SNAP-001")
            self.assertEqual(manifest["total_transaction_rows"], 4)
            self.assertGreaterEqual(len(manifest["parts"]), 2)
            # Verify each part is a valid multi-sheet workbook.
            for part in manifest["parts"]:
                with zipfile.ZipFile(io.BytesIO(zf.read(part["file"]))) as pzf:
                    self.assertIsNone(pzf.testzip())
                    self.assertEqual(len([n for n in pzf.namelist() if n.startswith("xl/tables/table")]), 3)

    def test_app_multisheet_plan_and_export_consent_binding(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data = root / "proj" / "DATA"
            data.mkdir(parents=True)
            (data / "reg.xlsx").write_bytes(b"synthetic")
            app = App(root / "ws")
            try:
                stage_update(data_dir=data, state_dir=app.state, processor=lambda p, rel: _sample_events())
                prop = app.proposal()
                draft = app.draft_choices({"run": prop["run"], "files": prop["files"], "draft_version": 0})
                app.save_choices({"run": prop["run"], "files": prop["files"], "draft_version": draft["draft_version"]})
                app.approve({"run": prop["run"]})

                plan = app.multisheet_plan({"explorer": "1"})
                self.assertEqual(plan["index_rows"], 2)
                self.assertEqual(plan["revision_rows"], 4)
                self.assertEqual(plan["transaction_rows"], 4)
                self.assertTrue(plan["preflight"]["fits_single_workbook"])
                self.assertEqual(len(plan["sample"]["index_rows"]),2)
                selected={key:list(reversed(plan[key])) for key in ("index_fields","revision_fields","transaction_fields")}
                profile=app.multisheet_profile({"name":"Reordered","columns":selected,"explorer":True})
                self.assertEqual(profile["columns"],selected)
                reused=app.multisheet_plan({"profile":"Reordered","explorer":"1"})
                self.assertEqual(reused["index_fields"],selected["index_fields"])
                self.assertEqual(reused["revision_fields"],selected["revision_fields"])
                with self.assertRaises(ValueError):
                    app.multisheet_plan({"columns":json.dumps(dict(selected,index_fields=selected["index_fields"][:-1]))})
                with self.assertRaises(ValueError):
                    app.multisheet_export({"explorer":"1","columns":json.dumps(selected),"preview":plan["preview"]})

                # Wrong preview token must be rejected.
                with self.assertRaises(ValueError):
                    app.multisheet_export({"explorer": "1", "preview": "bad-token"})

                wb, ctype, fname = app.multisheet_export({"explorer": "1", "preview": plan["preview"]})
                self.assertEqual(fname, "NMDC_DOCUMENT_INDEX.xlsx")
                self.assertIn("spreadsheetml", ctype)
                with zipfile.ZipFile(io.BytesIO(wb)) as zf:
                    self.assertIsNone(zf.testzip())
            finally:
                app.invalidate()
                app.lock.close()


if __name__ == "__main__":
    unittest.main()
