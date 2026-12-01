"""T02 (#58) tests: Discovery before extraction, newest-only dedup, encrypted/skipped-row coverage audit, and DATA immutability."""
import hashlib
import tempfile
import unittest
from pathlib import Path
import xlsxwriter

from v2.extraction_coverage import OLE2_MAGIC, audit_workbook_coverage, discover_sources


class UxT02FilesAndCoverageTests(unittest.TestCase):
    def test_discovery_dedup_temp_encrypted_and_unavailable_roots(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            data = root / "DATA"
            (data / "METHODS").mkdir(parents=True)
            wb_v1 = data / "METHODS" / "2701_Register_Rev1.xlsx"
            wb_v2 = data / "METHODS" / "2701_Register_Rev2.xlsx"
            for p, title in ((wb_v1, "V1"), (wb_v2, "V2")):
                with xlsxwriter.Workbook(str(p)) as wb:
                    wb.set_properties({"title": title})
                    ws = wb.add_worksheet("Procedures")
                    ws.write_row(0, 0, ["Document No.", "Document Title"])
                    ws.write_row(1, 0, ["2701-PR-001", title])
            # Set explicit mtimes so Rev2 is newer if core.xml timestamps tie.
            import os
            os.utime(wb_v1, (1700000000, 1700000000))
            os.utime(wb_v2, (1700100000, 1700100000))

            # Temp lock file and encrypted OLE2 file.
            (data / "METHODS" / "~$2701_Register_Rev2.xlsx").write_bytes(b"lock")
            enc = data / "METHODS" / "2722_Encrypted.xlsx"
            enc.write_bytes(OLE2_MAGIC + b"\x00" * 64)

            before_hashes = {
                p.name: hashlib.sha256(p.read_bytes()).hexdigest()
                for p in (wb_v1, wb_v2, enc)
            }

            result = discover_sources(
                roots=[
                    {"id": "src-1", "path": str(data), "enabled": True},
                    {"id": "src-missing", "path": str(root / "MISSING_DRIVE"), "enabled": True},
                ],
                approved_records=[{"Source File": "METHODS/2701_Register_Rev2.xlsx"}],
            )
            by_name = {f["filename"]: f for f in result["files"]}
            self.assertEqual(by_name["~$2701_Register_Rev2.xlsx"]["status"], "EXCLUDED_TEMP")
            self.assertEqual(by_name["2722_Encrypted.xlsx"]["status"], "ENCRYPTED_OR_PROTECTED")
            self.assertEqual(by_name["MISSING_DRIVE"]["status"], "SOURCE_UNAVAILABLE")
            self.assertEqual(by_name["2701_Register_Rev2.xlsx"]["status"], "READY")
            self.assertEqual(by_name["2701_Register_Rev2.xlsx"]["approved_rows"], 1)
            self.assertEqual(by_name["2701_Register_Rev1.xlsx"]["status"], "EXCLUDED_SUPERSEDED")
            self.assertFalse(by_name["2701_Register_Rev1.xlsx"]["included"])

            # Verify zero mutations on source workbooks.
            for p in (wb_v1, wb_v2, enc):
                self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(), before_hashes[p.name])

    def test_independent_coverage_auditor_detects_verified_partial_unextracted_and_encrypted(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            wb_path = root / "register.xlsx"
            with xlsxwriter.Workbook(str(wb_path)) as wb:
                ws1 = wb.add_worksheet("Procedures")
                ws1.write_row(0, 0, ["Doc No", "Title"])
                ws1.write_row(1, 0, ["D-1", "Row 2"])
                ws1.write_row(2, 0, ["D-2", "Row 3"])
                ws2 = wb.add_worksheet("UnknownLayout")
                ws2.write_row(0, 0, ["ColA", "ColB"])
                ws2.write_row(1, 0, ["X", "Y"])

            # Full coverage -> VERIFIED, zero flags.
            full = audit_workbook_coverage(
                wb_path,
                "METHODS/register.xlsx",
                [
                    {"Source File": "METHODS/register.xlsx", "Source Sheet": "Procedures", "Source Row": 2},
                    {"Source File": "METHODS/register.xlsx", "Source Sheet": "Procedures", "Source Row": 3},
                    {"Source File": "METHODS/register.xlsx", "Source Sheet": "UnknownLayout", "Source Row": 2},
                ],
            )
            self.assertEqual(full["coverage_status"], "ROW_COVERAGE_ONLY")
            self.assertEqual(full["flags"], [])

            # Missing row 3 in Procedures and entire UnknownLayout worksheet -> PARTIAL with exact worksheet/row flags.
            partial = audit_workbook_coverage(
                wb_path,
                "METHODS/register.xlsx",
                [{"Source File": "METHODS/register.xlsx", "Source Sheet": "Procedures", "Source Row": 2}],
            )
            self.assertEqual(partial["coverage_status"], "PARTIAL")
            self.assertEqual(partial["unaccounted_rows"], 2)
            codes = {(f["Worksheet Name"], f["Flag Code"], f["Source Row"]) for f in partial["flags"]}
            self.assertIn(("Procedures", "SKIPPED_ROWS", "3"), codes)
            self.assertIn(("UnknownLayout", "UNEXTRACTED_WORKSHEET", "2"), codes)

            # Encrypted workbook -> UNREADABLE with BLOCKING flag (never falsely VERIFIED).
            enc = root / "enc.xlsx"
            enc.write_bytes(OLE2_MAGIC + b"\x00" * 32)
            enc_res = audit_workbook_coverage(enc, "METHODS/enc.xlsx", [])
            self.assertEqual(enc_res["coverage_status"], "UNREADABLE")
            self.assertEqual(enc_res["flags"][0]["Flag Level"], "BLOCKING")
            self.assertEqual(enc_res["flags"][0]["Affected Count"], "UNKNOWN")

    def test_mapped_audit_detects_changed_value_even_when_row_is_present(self):
        from nmdc_profiler.extractor import read_sheet_model, discover_layout, extract_model, SentinelCase
        from nmdc_profiler.coverage import audit_model
        with tempfile.TemporaryDirectory() as td:
            root=Path(td);source=root/"METHODS"/"2701_Register.xlsx";source.parent.mkdir()
            with xlsxwriter.Workbook(str(source)) as wb:
                ws=wb.add_worksheet("Procedures ")
                ws.write_row(0,0,["Document No.","Document Title","Revision","Date","Ref","Status"])
                ws.write_row(1,0,["2701-PR-001","Test procedure","01","2026-01-02","TR-01","IFR"])
            model=read_sheet_model(source,root,"Procedures ")
            layout,_=discover_layout(model)
            self.assertIsNotNone(layout)
            rows,_=extract_model(SentinelCase("TEST","METHODS/2701_Register.xlsx","Procedures ","INCLUDE"),model,[])
            self.assertTrue(rows)
            self.assertFalse(audit_model(model,layout,rows)["issues"])
            changed=[dict(r,**{"Event Status":""}) for r in rows]
            self.assertTrue(any(i["code"]=="COVERAGE_EVENT_MISMATCH" and i["row"]==2 for i in audit_model(model,layout,changed)["issues"]))

    def test_explicit_serial_placeholders_not_confused_with_unknown_document_rows(self):
        from nmdc_profiler.extractor import read_sheet_model, discover_layout, extract_model, SentinelCase
        from nmdc_profiler.coverage import audit_model
        with tempfile.TemporaryDirectory() as td:
            root=Path(td);source=root/"METHODS"/"2701_Register.xlsx";source.parent.mkdir()
            with xlsxwriter.Workbook(str(source)) as wb:
                ws=wb.add_worksheet("Procedures")
                ws.write_row(0,0,["Sr. No.","Document No.","Document Title","Revision","Date","Ref","Status"])
                ws.write_row(1,0,[1,"2701-PR-001","Test procedure","01","2026-01-02","TR-01","IFR"])
                ws.write(2,0,2)
                ws.write(3,1,123456)
                ws.write(4,0,3);ws.write(4,2,"Orphan title")
                ws.write(5,0,4);ws.write(5,4,"2026-01-03")
                ws.write_formula(6,0,"=5",None,5)
            model=read_sheet_model(source,root,"Procedures")
            layout,_=discover_layout(model)
            rows,_=extract_model(SentinelCase("TEST","METHODS/2701_Register.xlsx","Procedures","INCLUDE"),model,[])
            audit=audit_model(model,layout,rows)
            self.assertEqual([x["row"] for x in audit["structural_evidence"] if x["reason"]=="SERIAL_ONLY_EMPTY_REGISTER_ROW"],[3])
            self.assertEqual({x["row"] for x in audit["issues"] if x["code"]=="COVERAGE_UNKNOWN_ROW"},{4,5,6,7})
            self.assertTrue(rows)
            self.assertEqual({int(r["Source Row"]) for r in rows},{2})
            self.assertEqual({r["Document No."] for r in rows},{"2701-PR-001"})
            # The same numeric cell with an ambiguous header must not be assumed structural.
            model.cells[(1,1)]="Unspecified number"
            audit=audit_model(model,layout,rows)
            self.assertIn(3,{x["row"] for x in audit["issues"] if x["code"]=="COVERAGE_UNKNOWN_ROW"})


if __name__ == "__main__":
    unittest.main()
