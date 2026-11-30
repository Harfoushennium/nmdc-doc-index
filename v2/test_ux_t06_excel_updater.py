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
            with self.assertRaisesRegex(ValueError, "Inspect and confirm"):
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


    def test_compatible_patch_preserves_formula_style_table_and_unrelated_parts(self):
        import xml.etree.ElementTree as ET
        from v2 import workbook_patch
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);target=root/"index.xlsx"
            ds=excel_multisheet.normalize_multisheet_datasets(_make_events())
            _write_user_edited_workbook(target,ds)
            # Add independent formula and formatting to an existing unrelated
            # worksheet through the fixture generator, not the updater.
            with zipfile.ZipFile(target) as z:
                original={n:z.read(n) for n in z.namelist()}
                note_part=workbook_patch._sheet_parts(z)["My Custom Notes"]
                note=ET.fromstring(original[note_part])
            data=note.find(workbook_patch.M+"sheetData")
            row=ET.SubElement(data,workbook_patch.M+"row",{"r":"3"})
            cell=ET.SubElement(row,workbook_patch.M+"c",{"r":"A3","s":"1"})
            ET.SubElement(cell,workbook_patch.M+"f").text="1+2"
            ET.SubElement(cell,workbook_patch.M+"v").text="3"
            original[note_part]=workbook_patch._emit(note)
            with zipfile.ZipFile(target,"w") as z:
                for n,b in original.items():z.writestr(n,b)
            before=target.read_bytes()
            # Update title and change one actual hyperlink. Reverse incoming row
            # order; user's remark must remain bound to the existing address.
            events=_make_events(order="reversed")
            events[1]["Document Link"]="https://example.invalid/a-updated.pdf"
            after=excel_multisheet.normalize_multisheet_datasets(events)
            plan=excel_updater.preview_workbook_update(target,after,target_fn=excel_target)
            self.assertEqual(plan["status"],"COMPATIBLE_IN_PLACE",plan)
            self.assertGreater(plan["changed_cells"],0)
            self.assertEqual(target.read_bytes(),before)
            result=excel_updater.safe_update_workbook(target,after,target_fn=excel_target,backup_dir=root/"backup",mode="update",expected_preview=plan["tokens"]["update"])
            self.assertEqual(Path(result["backup_path"]).read_bytes(),before)
            self.assertEqual(result["preservation"],"original_package_managed_table_patch")
            with zipfile.ZipFile(target) as z:
                self.assertEqual(z.read(note_part),original[note_part])
                self.assertEqual(z.read("xl/styles.xml"),original["xl/styles.xml"])
                for n,b in original.items():
                    if n.startswith("xl/tables/"):self.assertEqual(z.read(n),b)
                self.assertTrue(any(b"a-updated.pdf" in z.read(n) for n in z.namelist() if n.endswith(".rels")))
            grid=excel_updater._read_ooxml_sheets(target)["INDEX"]
            h=grid[0]
            vals={r[h.index("Global_Document_Key")]:r for r in grid[1:]}
            self.assertEqual(vals["P001|DOC-A"][h.index("Document Title")],"Alpha Approved Title")
            self.assertEqual(vals["P001|DOC-A"][h.index("Owner Remark")],"Keep with Alpha")
            self.assertEqual(vals["P001|DOC-B"][h.index("Owner Remark")],"Keep with Beta")
            stable=excel_updater.preview_workbook_update(target,after,target_fn=excel_target)
            self.assertEqual(stable["changed_cells"],0,stable)

    def test_append_and_stale_preview_and_locked_replace(self):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);target=root/"index.xlsx"
            _write_user_edited_workbook(target,excel_multisheet.normalize_multisheet_datasets(_make_events()))
            ds=excel_multisheet.normalize_multisheet_datasets(_make_events(include_doc3=True))
            before=target.read_bytes()
            plan=excel_updater.preview_workbook_update(target,ds,target_fn=excel_target)
            self.assertEqual(plan["status"],"COMPATIBLE_IN_PLACE",plan)
            self.assertEqual(plan["counts"]["INDEX"]["added"],1)
            with patch("v2.excel_updater.os.replace",side_effect=PermissionError("locked")):
                with self.assertRaises(PermissionError):
                    excel_updater.safe_update_workbook(target,ds,target_fn=excel_target,backup_dir=root/"backup",mode="update",expected_preview=plan["tokens"]["update"])
            self.assertEqual(target.read_bytes(),before)
            result=excel_updater.safe_update_workbook(target,ds,target_fn=excel_target,backup_dir=root/"backup",mode="update",expected_preview=plan["tokens"]["update"])
            self.assertEqual(len(excel_updater._read_ooxml_sheets(target)["INDEX"]),4)
            self.assertEqual(Path(result["backup_path"]).read_bytes(),before)
            with self.assertRaisesRegex(ValueError,"Inspect and confirm"):
                excel_updater.safe_update_workbook(target,ds,target_fn=excel_target,backup_dir=root/"backup",mode="update",expected_preview=plan["tokens"]["update"])
            smaller=excel_multisheet.normalize_multisheet_datasets(_make_events())
            self.assertEqual(excel_updater.preview_workbook_update(target,smaller,target_fn=excel_target)["status"],"VERSIONED_COPY_REQUIRED")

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

    def test_preview_rejects_unkeyed_user_notes_and_offers_explorer_copy_only(self):
        import xml.etree.ElementTree as ET
        from v2 import workbook_patch
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);target=root/"index.xlsx"
            ds=excel_multisheet.normalize_multisheet_datasets(_make_events())
            _write_user_edited_workbook(target,ds)
            plan=excel_updater.preview_workbook_update(target,ds,target_fn=excel_target,include_explorer=True)
            self.assertEqual(plan["status"],"VERSIONED_COPY_REQUIRED")
            self.assertNotIn("update",plan["tokens"])
            with zipfile.ZipFile(target) as z:
                original={n:z.read(n) for n in z.namelist()}
                part=workbook_patch._sheet_parts(z)["INDEX"]
            ws=ET.fromstring(original[part])
            data=ws.find(workbook_patch.M+"sheetData")
            from xlsxwriter.utility import xl_col_to_name
            note_col=xl_col_to_name(len(ds["index_fields"]))
            row=ET.SubElement(data,workbook_patch.M+"row",{"r":"4"})
            cell=ET.SubElement(row,workbook_patch.M+"c",{"r":note_col+"4","t":"inlineStr"})
            inline=ET.SubElement(cell,workbook_patch.M+"is")
            ET.SubElement(inline,workbook_patch.M+"t").text="Unkeyed user note must not disappear"
            original[part]=workbook_patch._emit(ws)
            with zipfile.ZipFile(target,"w") as z:
                for n,b in original.items():z.writestr(n,b)
            before=target.read_bytes()
            with self.assertRaisesRegex(ValueError,"Unkeyed"):
                excel_updater.preview_workbook_update(target,ds,target_fn=excel_target)
            with self.assertRaisesRegex(ValueError,"Unkeyed"):
                excel_updater.safe_update_workbook(target,ds,target_fn=excel_target,backup_dir=root/"backup",mode="versioned_copy")
            self.assertEqual(target.read_bytes(),before)
            self.assertEqual(list(root.glob("*_updated_*.xlsx")),[])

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
