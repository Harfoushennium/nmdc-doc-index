"""T06 (#62) acceptance tests: safe existing-workbook inspection, key-preserving updates, and XLSM safety."""
import hashlib
import io
import tempfile
import unittest
import zipfile
from pathlib import Path

import xlsxwriter

from v2 import excel_multisheet, excel_updater
from v2.launcher import App, excel_target


def _make_events(order="normal", include_doc3=False):
    rows = [
        {
            "Event_Key": "E1",
            "Global_Document_Key": "P001|DOC-A",
            "Revision_Key": "P001|DOC-A|01",
            "Project No.": "0001",
            "Source Family": "METHODS",
            "Discipline": "Marine",
            "Category": "Procedure",
            "Subcategory": "Install",
            "Document No.": "DOC-A",
            "Document Title": "Alpha Approved Title",
            "Company Document No.": "CA-1",
            "Revision": "01",
            "Event Date": "2026-11-20",
            "Event Status": "IFC",
            "Document Link": "https://example.invalid/a.pdf",
            "Original_Hyperlink_Target": "https://example.invalid/a.pdf",
            "Source File": "reg.xlsx",
            "Source Sheet": "Procedures",
            "Source Row": 2,
            "Source Cell": "A2",
            "Source Workbook Path": r"C:\DATA\reg.xlsx",
        },
        {
            "Event_Key": "E2",
            "Global_Document_Key": "P001|DOC-B",
            "Revision_Key": "P001|DOC-B|02",
            "Project No.": "0001",
            "Source Family": "METHODS",
            "Discipline": "Marine",
            "Category": "Procedure",
            "Subcategory": "Install",
            "Document No.": "DOC-B",
            "Document Title": "Beta Approved Title",
            "Company Document No.": "CB-2",
            "Revision": "02",
            "Event Date": "2026-11-25",
            "Event Status": "IFC",
            "Document Link": "https://example.invalid/b.pdf",
            "Original_Hyperlink_Target": "https://example.invalid/b.pdf",
            "Source File": "reg.xlsx",
            "Source Sheet": "Procedures",
            "Source Row": 3,
            "Source Cell": "A3",
            "Source Workbook Path": r"C:\DATA\reg.xlsx",
        },
    ]
    if include_doc3:
        rows.append({
            **rows[0],
            "Event_Key": "E3",
            "Global_Document_Key": "P001|DOC-ORPHAN",
            "Revision_Key": "P001|DOC-ORPHAN|00",
            "Document No.": "DOC-ORPHAN",
            "Document Title": "Soon Removed Doc",
        })
    if order == "reversed":
        rows = list(reversed(rows))
    return rows


def _write_user_edited_workbook(path: Path, ds: dict) -> None:
    """Create a workbook with user-added 'Owner Remark', a manual edit on DOC-A title, and an unrelated sheet."""
    fields = list(ds["index_fields"]) + ["Owner Remark"]
    rows = []
    for r in ds["index_rows"]:
        item = dict(r)
        k = item["Global_Document_Key"]
        if k == "P001|DOC-A":
            item["Owner Remark"] = "Keep with Alpha"
            item["Document Title"] = "Manual User Edit On Title"
        elif k == "P001|DOC-B":
            item["Owner Remark"] = "Keep with Beta"
        elif k == "P001|DOC-ORPHAN":
            item["Owner Remark"] = "Critical orphan note"
        rows.append(item)

    with xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False}) as book:
        date_fmt = book.add_format({"num_format": "dd/mm/yyyy"})
        hdr_fmt = book.add_format({"bold": True})
        excel_multisheet._write_table_sheet(book, "INDEX", "NMDC_INDEX", rows, fields, target_fn=excel_target, date_fmt=date_fmt, header_fmt=hdr_fmt)
        excel_multisheet._write_table_sheet(book, "REVISION HISTORY", "NMDC_REVISION_HISTORY", ds["revision_rows"], ds["revision_fields"], target_fn=excel_target, date_fmt=date_fmt, header_fmt=hdr_fmt)
        excel_multisheet._write_table_sheet(book, "TRANSACTION HISTORY", "NMDC_TRANSACTION_HISTORY", ds["transaction_rows"], ds["transaction_fields"], target_fn=excel_target, date_fmt=date_fmt, header_fmt=hdr_fmt)
        notes = book.add_worksheet("My Custom Notes")
        notes.write_string(0, 0, "Personal Tracker")
        notes.write_string(1, 0, "Do not delete")


class UxT06ExcelUpdaterTests(unittest.TestCase):
    def test_key_preserving_update_archives_orphans_detects_conflicts_and_backs_up(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            target = root / "outputs" / "NMDC_DOCUMENT_INDEX.xlsx"
            target.parent.mkdir(parents=True)
            backup_dir = root / "backups"

            ds1 = excel_multisheet.normalize_multisheet_datasets(_make_events(include_doc3=True))
            _write_user_edited_workbook(target, ds1)

            orig_sha = hashlib.sha256(target.read_bytes()).hexdigest()
            info = excel_updater.inspect_target_workbook(target)
            self.assertEqual(info["status"], "VERSIONED_COPY_REQUIRED")
            self.assertIn("Owner Remark", info["user_columns"]["INDEX"])
            self.assertIn("My Custom Notes", info["unrelated_sheets"])

            # Until lossless workbook preservation is implemented, even a simple keyed
            # workbook must not be overwritten. Exercise the safe versioned-copy path.
            ds2 = excel_multisheet.normalize_multisheet_datasets(_make_events(order="reversed", include_doc3=False))
            with self.assertRaisesRegex(ValueError, "In-place replacement is disabled"):
                excel_updater.safe_update_workbook(target, ds2, target_fn=excel_target, backup_dir=backup_dir, mode="update")
            self.assertEqual(hashlib.sha256(target.read_bytes()).hexdigest(), orig_sha)
            res = excel_updater.safe_update_workbook(
                target, ds2, target_fn=excel_target, backup_dir=backup_dir, mode="versioned_copy", reconcile_policy="keep_approved"
            )
            self.assertEqual(res["backup_sha256"], orig_sha)
            self.assertTrue(Path(res["backup_path"]).is_file())
            self.assertEqual(res["archived_orphans_count"], 1)
            self.assertGreaterEqual(res["managed_conflicts_count"], 1)
            self.assertIn("My Custom Notes", res["unrelated_sheets_preserved"])

            self.assertEqual(hashlib.sha256(target.read_bytes()).hexdigest(), orig_sha)
            sheets = excel_updater._read_ooxml_sheets(Path(res["output_path"]))
            self.assertIn("ARCHIVED_USER_NOTES", sheets)
            self.assertIn("My Custom Notes", sheets)
            self.assertEqual(sheets["My Custom Notes"][1][0], "Do not delete")

            idx_grid = sheets["INDEX"]
            headers = idx_grid[0]
            k_i = headers.index("Global_Document_Key")
            t_i = headers.index("Document Title")
            rem_i = headers.index("Owner Remark")
            mapped = {r[k_i]: (r[t_i], r[rem_i]) for r in idx_grid[1:] if len(r) > rem_i}
            self.assertEqual(mapped["P001|DOC-A"], ("Alpha Approved Title", "Keep with Alpha"))
            self.assertEqual(mapped["P001|DOC-B"], ("Beta Approved Title", "Keep with Beta"))
            self.assertEqual(sheets["ARCHIVED_USER_NOTES"][1][1], "P001|DOC-ORPHAN")
            self.assertIn("Critical orphan note", str(sheets["ARCHIVED_USER_NOTES"][1][3]))

    def test_xlsm_blocks_in_place_and_allows_safe_versioned_copy(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsm = root / "outputs" / "legacy_macro.xlsm"
            xlsm.parent.mkdir(parents=True)
            ds = excel_multisheet.normalize_multisheet_datasets(_make_events())
            base_bytes = excel_multisheet.build_multisheet_workbook(ds, target_fn=excel_target)
            with zipfile.ZipFile(xlsm, "w") as out_z:
                with zipfile.ZipFile(io.BytesIO(base_bytes), "r") as src_z:
                    for item in src_z.infolist():
                        out_z.writestr(item, src_z.read(item.filename))
                out_z.writestr("xl/vbaProject.bin", b"FAKE_VBA_PROJECT")

            before_sha = hashlib.sha256(xlsm.read_bytes()).hexdigest()
            info = excel_updater.inspect_target_workbook(xlsm)
            self.assertEqual(info["status"], "VERSIONED_COPY_REQUIRED")
            self.assertTrue(info["has_macros"])

            with self.assertRaises(ValueError):
                excel_updater.safe_update_workbook(xlsm, ds, target_fn=excel_target, backup_dir=root / "bkp", mode="update")
            self.assertEqual(hashlib.sha256(xlsm.read_bytes()).hexdigest(), before_sha)

            res = excel_updater.safe_update_workbook(xlsm, ds, target_fn=excel_target, backup_dir=root / "bkp", mode="versioned_copy")
            self.assertTrue(Path(res["output_path"]).is_file())
            self.assertTrue(res["output_path"].endswith(".xlsx"))
            self.assertEqual(hashlib.sha256(xlsm.read_bytes()).hexdigest(), before_sha)

    def test_app_rejects_output_inside_data_or_workspace(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data = root / "proj" / "DATA"
            data.mkdir(parents=True)
            (data / "reg.xlsx").write_bytes(b"synthetic")
            app = App(root / "ws")
            try:
                app.select({"selected_path": str(data)})
                with self.assertRaises(ValueError):
                    app.inspect_workbook({"path": str(data / "reg.xlsx")})
                with self.assertRaises(ValueError):
                    app.inspect_workbook({"path": str(app.root / "bad.xlsx")})
            finally:
                app.invalidate()
                app.lock.close()


if __name__ == "__main__":
    unittest.main()
