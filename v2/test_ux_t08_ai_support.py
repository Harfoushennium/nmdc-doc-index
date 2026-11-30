"""T08 (#64) acceptance tests: AI Support Centre, parser profiles, and safe update package verification."""
import hashlib
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from nmdc_profiler import parser_profiles
from v2 import ai_support
from v2.launcher import App


class UxT08AiSupportTests(unittest.TestCase):
    def test_diagnostics_redacted_support_reports_and_lifecycle(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            data = root / "proj" / "DATA"
            data.mkdir(parents=True)
            reports = root / "OUTSIDE_REPORTS"
            reports.mkdir(parents=True)
            app = App(root / "ws")
            try:
                app.select({"selected_path": str(data)})
                app.select_report_directory({"selected_path": str(reports)})

                diag = ai_support.collect_health_diagnostics(app)
                self.assertEqual(diag["overall"], "ok")
                self.assertTrue(any(c["id"] == "parser_profiles" for c in diag["checks"]))

                # Secret redaction in support report text
                rep1 = ai_support.create_support_report(app, {
                    "category": "extraction_issue",
                    "title": "Sheet skipped with Bearer secret_abc123",
                    "summary": "Observed password=topsecret in log note",
                    "screen": "Files",
                })
                self.assertEqual(rep1["report_id"], "SUP-0001")
                folder = Path(rep1["folder"])
                self.assertTrue(folder.is_relative_to((reports / "SUPPORT_REPORTS").resolve()))
                md_text = (folder / "SUPPORT_REPORT.md").read_text(encoding="utf-8")
                self.assertNotIn("secret_abc123", md_text)
                self.assertNotIn("topsecret", md_text)
                self.assertIn("[REDACTED]", md_text)

                # Cannot mark verified_closed without retry verification
                with self.assertRaises(ValueError):
                    ai_support.update_support_status(app, {"report_id": "SUP-0001", "status": "verified_closed"})

                # A client cannot fabricate actual retry evidence by sending a boolean.
                with self.assertRaisesRegex(ValueError, "recorded engine retry evidence"):
                    ai_support.update_support_status(app, {
                        "report_id": "SUP-0001", "status": "verified_closed", "retry_verified": True
                    })
                self.assertEqual(ai_support.load_support_register(app)[0]["status"], "reported")
                self.assertTrue((folder / "AI_REPAIR_REQUEST.md").is_file())

                # Second report cross-references SUP-0001 without duplicate linkage
                rep2 = ai_support.create_support_report(app, {
                    "category": "excel_export_issue",
                    "title": "Follow-up",
                    "summary": "Related to first check",
                    "root_issue_id": "SUP-0001",
                })
                self.assertEqual(rep2["report_id"], "SUP-0002")
                self.assertEqual(rep2["root_issue_id"], "SUP-0001")
            finally:
                app.invalidate()
                app.lock.close()

    def test_selected_support_evidence_requires_exact_reviewed_preview(self):
        import base64
        import struct
        import zlib
        def chunk(kind,body):
            return struct.pack(">I",len(body))+kind+body+struct.pack(">I",zlib.crc32(kind+body)&0xffffffff)
        png=b"\x89PNG\r\n\x1a\n"+chunk(b"IHDR",struct.pack(">IIBBBBB",1,1,8,2,0,0,0))+chunk(b"IDAT",zlib.compress(b"\0\xff\xff\xff"))+chunk(b"IEND",b"")
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);data=root/"project"/"DATA";data.mkdir(parents=True)
            reports=root/"reports";reports.mkdir()
            app=App(root/"workspace")
            try:
                app.select({"selected_path":str(data)})
                app.select_report_directory({"selected_path":str(reports)})
                evidence={"sample_text":"Synthetic header; password=do-not-copy","screenshot_png":base64.b64encode(png).decode(),
                    "issue_url":"https://github.com/example/repo/issues/1","pull_url":"https://github.com/example/repo/pull/2"}
                body={"title":"Selected evidence","summary":"Synthetic example","evidence":evidence,"include_diagnostics":False}
                with self.assertRaisesRegex(ValueError,"reviewed"):
                    ai_support.preview_support_report(app,body)
                evidence["reviewed"]=True
                preview=ai_support.preview_support_report(app,body)
                self.assertNotIn("do-not-copy",json.dumps(preview))
                self.assertEqual(len(preview["preview"]["attachments"]),2)
                with self.assertRaisesRegex(ValueError,"preview"):
                    ai_support.create_support_report(app,body)
                with self.assertRaisesRegex(ValueError,"context changed"):
                    ai_support.create_support_report(app,{**body,"preview_token":preview["token"],"evidence":{**evidence,"sample_text":"Changed sample"}})
                with self.assertRaisesRegex(ValueError,"GitHub"):
                    ai_support.preview_support_report(app,{**body,"evidence":{**evidence,"issue_url":"https://example.com/?token=bad"}})
                result=ai_support.create_support_report(app,{**body,"preview_token":preview["token"]})
                folder=Path(result["folder"])
                self.assertEqual((folder/"REVIEWED_SCREENSHOT.png").read_bytes(),png)
                self.assertIn("[REDACTED]",(folder/"SANITIZED_SAMPLE.txt").read_text())
                self.assertNotIn("do-not-copy",(folder/"SANITIZED_SAMPLE.txt").read_text())
                self.assertEqual(result["links"]["pull_url"],evidence["pull_url"])
                self.assertEqual(len(ai_support.load_support_register(app)),1)
            finally:
                app.invalidate();app.lock.close()

    def test_structure_based_parser_profiles_onboarding(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg = Path(tmp)
            (cfg / "parser_profiles.json").write_text(json.dumps({
                "profiles": [{
                    "profile_id": "client_custom_mdl",
                    "family": "TECH",
                    "description": "Custom client MDL layout",
                    "required_headers": ["Doc Code", "Deliverable Title"],
                    "optional_headers": ["Rev No", "Status"],
                    "sheet_hints": ["mdl"],
                    "priority": 5,
                }]
            }), encoding="utf-8")
            profs = parser_profiles.load_profiles(cfg)
            matched = parser_profiles.match_profile(["Doc Code", "Deliverable Title", "Rev No"], "Project MDL", profs)
            self.assertIsNotNone(matched)
            self.assertEqual(matched["profile_id"], "client_custom_mdl")

    def test_custom_flat_profile_runs_through_real_extraction_and_cache_invalidation(self):
        import time
        import xlsxwriter
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);data=root/"project"/"DATA";(data/"METHODS").mkdir(parents=True)
            source=data/"METHODS"/"2701_Methods_Register.xlsx"
            with xlsxwriter.Workbook(str(source)) as wb:
                ws=wb.add_worksheet("Procedures")
                ws.write_row(0,0,["Asset Record","Scope Description","Edition","Sent On","Dispatch Ref","Client Decision","Reviewer Notes"])
                ws.write_row(1,0,["2701-PR-001","Test pipeline","01","2026-01-10","TR-101","IFC","Retain this note"])
                ws.write_row(2,0,["2701-PR-001","Test pipeline","02","2026-01-20","TR-102","AFC","Second revision"])
            before=hashlib.sha256(source.read_bytes()).hexdigest()
            app=App(root/"workspace")
            def scan():
                app.start(False)
                deadline=time.monotonic()+45
                while app.job["status"]=="running" and time.monotonic()<deadline:time.sleep(.05)
                self.assertEqual(app.job["status"],"complete",app.job)
                return app.proposal()
            try:
                app.select({"selected_path":str(data)})
                first=scan()
                self.assertTrue(any("UNRECOGNIZED_LAYOUT" in f["Flag Code"] for f in first["flags"]),first["flags"])
                profile={"profile_id":"flat-client-register","family":"METHODS","layout_kind":"flat_event",
                         "required_headers":["Document No.","Document Title","Revision","Event Date","Event Reference","Event Status"],
                         "column_aliases":{"Document No.":["Asset Record"],"Document Title":["Scope Description"],"Revision":["Edition"],
                            "Event Date":["Sent On"],"Event Reference":["Dispatch Ref"],"Event Status":["Client Decision"]},
                         "sheet_hints":["procedures"]}
                cfg=app.config/"parser_profiles.json"
                flag=next(f for f in first["flags"] if "UNRECOGNIZED_LAYOUT" in f["Flag Code"])
                request={"category":"extraction_issue","title":"Unrecognized layout","summary":"Repair synthetic layout","run":first["run"],"flag_id":flag["Flag ID"]}
                preview=ai_support.preview_support_report(app,request)
                report=ai_support.create_support_report(app,{**request,"preview_token":preview["token"]})
                from nmdc_profiler.update_engine import DEFAULT_PARSER_VERSION
                payload=json.dumps({"profiles":[profile]}).encode()
                package=root/"repair.zip"
                with zipfile.ZipFile(package,"w") as z:
                    z.writestr("parser_profiles.json",payload)
                    z.writestr("package-manifest.json",json.dumps({"schema":"nmdc-update-package-v1","kind":"parser-profile-config","target_parser_version":DEFAULT_PARSER_VERSION,"report_id":report["report_id"],"test_evidence":"Synthetic flat-register regression","files":{"parser_profiles.json":{"sha256":hashlib.sha256(payload).hexdigest(),"bytes":len(payload)}}}))
                body={"path":str(package),"report_id":report["report_id"],"confirm":True,"expected_sha256":hashlib.sha256(package.read_bytes()).hexdigest()}
                with self.assertRaises(ValueError):ai_support.apply_profile_update(app,{**body,"expected_sha256":"0"*64})
                self.assertFalse(cfg.exists())
                installed=ai_support.apply_profile_update(app,body)
                self.assertEqual(installed["status"],"installed")
                with self.assertRaises(ValueError):ai_support.verify_support_retry(app,{"report_id":report["report_id"]})
                second=scan()
                self.assertFalse(any("UNRECOGNIZED_LAYOUT" in f["Flag Code"] or f["Flag Code"]=="PARSER_ERROR" for f in second["flags"]),second["flags"])
                from nmdc_profiler.excel_bridge import load_latest_stage
                rows=load_latest_stage(app.state)["records"]
                self.assertEqual(len(rows),2)
                self.assertEqual({r["Revision"] for r in rows},{"01","02"})
                self.assertEqual({r["Event Reference"] for r in rows},{"TR-101","TR-102"})
                self.assertEqual({r["Event Date"] for r in rows},{"2026-01-10","2026-01-20"})
                self.assertEqual({r["Event Status"] for r in rows},{"IFC","AFC"})
                self.assertTrue(all(r["Parser Profile ID"]=="flat-client-register" for r in rows))
                self.assertIn("Retain this note",rows[0]["Row Metadata JSON"])
                self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(),before)
                # Reinstalling the exact same package must invalidate evidence
                # from the previous run, even though its configuration hash agrees.
                ai_support.apply_profile_update(app,body)
                with self.assertRaisesRegex(ValueError,"after installation"):
                    ai_support.verify_support_retry(app,{"report_id":report["report_id"]})
                second=scan()
                closed=ai_support.verify_support_retry(app,{"report_id":report["report_id"]})
                self.assertTrue(closed["retry_verified"])
                self.assertEqual(closed["retry_evidence"]["events"],2)
                app.save_choices(second);app.approve({"run":second["run"]})
                self.assertEqual(len(app.approved()["records"]),2)
                # Changed aliases must invalidate the existing extraction cache.
                profile["column_aliases"]["Document No."]=["Unknown column"]
                cfg.write_text(json.dumps({"profiles":[profile]}),encoding="utf-8")
                third=scan()
                self.assertTrue(any("UNRECOGNIZED_LAYOUT" in f["Flag Code"] for f in third["flags"]),third["flags"])
                self.assertEqual(len(app.approved()["records"]),2)
            finally:app.invalidate();app.lock.close()

    def test_verify_update_package_strict_security_checks(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            payload = b"verified update content"
            sha = hashlib.sha256(payload).hexdigest()

            # 1. Valid package passes
            good = root / "good.zip"
            with zipfile.ZipFile(good, "w") as zf:
                zf.writestr("app/config.json", payload)
                zf.writestr("package-manifest.json", json.dumps({
                    "schema": "nmdc-update-package-v1",
                    "version": "2.1.0",
                    "channel": "stable",
                    "files": {"app/config.json": {"sha256": sha, "bytes": len(payload)}},
                }))
            res = ai_support.verify_update_package(good)
            self.assertTrue(res["verified"])  # checksum integrity only
            self.assertFalse(res["publisher_verified"])
            self.assertFalse(res["installable"])
            self.assertEqual(res["files_verified"], 1)

            # 2. Tampered hash rejected
            bad_hash = root / "bad_hash.zip"
            with zipfile.ZipFile(bad_hash, "w") as zf:
                zf.writestr("app/config.json", b"tampered")
                zf.writestr("package-manifest.json", json.dumps({
                    "schema": "nmdc-update-package-v1",
                    "version": "2.1.0",
                    "files": {"app/config.json": {"sha256": sha, "bytes": len(payload)}},
                }))
            with self.assertRaises(ValueError):
                ai_support.verify_update_package(bad_hash)

            # 3. TEST_ONLY channel rejected
            test_only = root / "test_only.zip"
            with zipfile.ZipFile(test_only, "w") as zf:
                zf.writestr("app/config.json", payload)
                zf.writestr("package-manifest.json", json.dumps({
                    "schema": "nmdc-update-package-v1",
                    "version": "2.1.0",
                    "channel": "TEST_ONLY",
                    "files": {"app/config.json": {"sha256": sha, "bytes": len(payload)}},
                }))
            with self.assertRaises(ValueError):
                ai_support.verify_update_package(test_only)

            # 4. Path traversal rejected
            trav = root / "trav.zip"
            with zipfile.ZipFile(trav, "w") as zf:
                zf.writestr("../escape.txt", payload)
                zf.writestr("package-manifest.json", json.dumps({
                    "schema": "nmdc-update-package-v1",
                    "version": "2.1.0",
                    "files": {"../escape.txt": {"sha256": sha, "bytes": len(payload)}},
                }))
            with self.assertRaises(ValueError):
                ai_support.verify_update_package(trav)


if __name__ == "__main__":
    unittest.main()
