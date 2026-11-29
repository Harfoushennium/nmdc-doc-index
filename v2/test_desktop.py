"""Public native-selection semantics and pure desktop launch policy."""
import json
import os
import shutil
import subprocess
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from pathlib import Path

from v2.launcher import App, server_for
from v2.native_dialogs import pick_path


class NativeSelectionTests(unittest.TestCase):
    def test_native_cancel_leaves_settings_and_approved_state_untouched(self):
        with tempfile.TemporaryDirectory() as directory:
            app = App(Path(directory) / "workspace")
            try:
                before = dict(app.settings)
                self.assertEqual(app.select({"selected_path": ""}), before)
                self.assertEqual(app.preview_legacy({"selected_path": ""}), {"cancelled": True})
                self.assertEqual(app.restore_copy({"selected_path": ""}), {"status": "cancelled"})
                self.assertEqual(app.settings, before)
                self.assertEqual(app.approved()["records"], [])
            finally:
                app.invalidate(); app.lock.close()

    def test_selected_paths_reject_invalid_types_files_missing_and_overlap(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); source = root / "DATA"; source.mkdir()
            file = source / "a.txt"; file.write_text("fixture")
            for value in (None, [], 12, "bad\x00path", str(file), str(root / "missing")):
                with self.assertRaises((ValueError, OSError)):
                    pick_path({"selected_path": value}, "test")
            with self.assertRaises(ValueError):
                pick_path({"selected_path": str(file)}, "test", archive=True)
            app = App(root / "workspace")
            try:
                app.select({"selected_path": str(source)})
                self.assertEqual(Path(app.settings["data_dir"]), source.resolve())
                with self.assertRaises(ValueError):
                    app.select({"selected_path": str(app.root)})
                self.assertEqual(Path(app.settings["data_dir"]), source.resolve())
                self.assertTrue(app.settings["requires_rescan"])
                self.assertEqual(file.read_text(), "fixture")
            finally:
                app.invalidate(); app.lock.close()

    def test_owned_recovery_selection_restores_only_to_new_workspace(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); app = App(root / "workspace")
            try:
                bundle = app.backup("native selection test")
                result = app.restore_copy({"selected_path": bundle["path"]})
                self.assertNotEqual(Path(result["workspace"]), app.root)
                self.assertTrue(Path(result["workspace"]).is_dir())
                self.assertEqual(app.approved()["records"], [])
            finally:
                app.invalidate(); app.lock.close()

    def test_native_http_selection_keeps_token_origin_and_workspace_validation(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory); source = root / "DATA"; source.mkdir()
            app = App(root / "workspace"); server = server_for(app)
            thread = threading.Thread(target=server.serve_forever, daemon=True); thread.start()
            origin = "http://127.0.0.1:" + str(server.server_port)
            def request(path, body, *, token=True):
                headers = {"Content-Type": "application/json", "Origin": origin}
                if token: headers["Authorization"] = "Bearer " + app.token
                return urllib.request.urlopen(urllib.request.Request(origin + path, json.dumps(body).encode(), headers), timeout=5)
            try:
                with self.assertRaises(urllib.error.HTTPError) as denied:
                    request("/api/select", {"selected_path": str(source)}, token=False)
                self.assertEqual(denied.exception.code, 403)
                with request("/api/select", {"selected_path": str(source)}) as response:
                    self.assertEqual(Path(json.load(response)["data_dir"]), source.resolve())
                with urllib.request.urlopen(origin + "/desktop_bridge.js") as response:
                    self.assertIn(b"nmdcDesktopSelection", response.read())
                with request("/api/exit", {}) as response:
                    self.assertEqual(json.load(response)["status"], "closing")
            finally:
                server.shutdown(); thread.join(5); server.server_close(); app.invalidate(); app.lock.close()

    def test_desktop_bridge_browser_and_native_roundtrip(self):
        node = shutil.which("node")
        if not node: self.skipTest("Node is required for frontend bridge behavioral checks")
        subprocess.run([node, str(Path(__file__).parent / "desktop/tests/bridge.cjs")], check=True, timeout=15)

    @unittest.skipUnless(os.name == "nt", "Windows native command-line/origin policy harness")
    def test_compiled_shell_policy(self):
        compiler = Path(os.environ["WINDIR"]) / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
        if not compiler.exists(): self.skipTest(".NET Framework build compiler unavailable")
        desktop = Path(__file__).parent / "desktop"
        with tempfile.TemporaryDirectory() as directory:
            binary = Path(directory) / "ShellPolicyTests.exe"
            subprocess.run([str(compiler), "/nologo", "/out:" + str(binary), str(desktop / "ShellPolicy.cs"),
                            str(desktop / "tests/ShellPolicyTests.cs")], check=True, timeout=30)
            subprocess.run([str(binary)], check=True, timeout=10)
