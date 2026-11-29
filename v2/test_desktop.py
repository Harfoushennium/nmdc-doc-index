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

    def test_n01_n02_n10_native_host_startup_unicode_single_writer_and_idle_exit(self):
        import re, sys, urllib.parse
        with tempfile.TemporaryDirectory() as directory:
            workspace = Path(directory) / "NMDC Space 日本語"
            env = os.environ.copy()
            env["PYTHONPATH"] = str(Path(__file__).resolve().parents[1])
            proc = subprocess.Popen(
                [sys.executable, "-m", "v2.launcher", "--workspace", str(workspace), "--no-browser", "--native-host"],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                env=env,
            )
            try:
                line = proc.stdout.readline().strip()
                prefix = "NMDC V2 running. Close using Exit in the app. "
                self.assertTrue(line.startswith(prefix), line)
                url = line[len(prefix):]
                parsed = urllib.parse.urlsplit(url)
                self.assertEqual(parsed.scheme, "http")
                self.assertEqual(parsed.hostname, "127.0.0.1")
                self.assertTrue(parsed.port and parsed.port != 80)
                self.assertEqual(parsed.path, "/")
                self.assertRegex(parsed.fragment, r"^[A-Za-z0-9_-]{32,128}$")
                origin = f"http://127.0.0.1:{parsed.port}"
                token = parsed.fragment

                # Second writer to same workspace fails closed without affecting first instance.
                second = subprocess.run(
                    [sys.executable, "-m", "v2.launcher", "--workspace", str(workspace), "--no-browser", "--native-host"],
                    capture_output=True,
                    text=True,
                    timeout=15,
                    env=env,
                )
                self.assertNotEqual(second.returncode, 0)
                self.assertIsNone(proc.poll())

                # Dashboard HTML & bridge served cleanly.
                with urllib.request.urlopen(origin + "/", timeout=5) as resp:
                    html = resp.read().decode("utf-8")
                    self.assertIn("Dashboard", html)
                    self.assertIn("/desktop_bridge.js", html)

                # Foreign origin denied (N10) without mutating settings.
                req_foreign = urllib.request.Request(
                    origin + "/api/select",
                    json.dumps({"selected_path": str(directory)}).encode(),
                    {"Content-Type": "application/json", "Origin": "https://evil.example", "Authorization": "Bearer " + token},
                )
                with self.assertRaises(urllib.error.HTTPError) as denied:
                    urllib.request.urlopen(req_foreign, timeout=5)
                self.assertEqual(denied.exception.code, 403)

                # --native-host refuses unowned Tk fallback when selected_path is omitted.
                req_no_path = urllib.request.Request(
                    origin + "/api/select",
                    json.dumps({}).encode(),
                    {"Content-Type": "application/json", "Origin": origin, "Authorization": "Bearer " + token},
                )
                with self.assertRaises(urllib.error.HTTPError) as bad:
                    urllib.request.urlopen(req_no_path, timeout=5)
                self.assertEqual(bad.exception.code, 400)
                self.assertIn("owned native selection", bad.exception.read().decode("utf-8"))

                # Idle authenticated Exit stops cleanly and releases lock.
                req_exit = urllib.request.Request(
                    origin + "/api/exit",
                    b"{}",
                    {"Content-Type": "application/json", "Origin": origin, "Authorization": "Bearer " + token},
                )
                with urllib.request.urlopen(req_exit, timeout=5) as resp:
                    self.assertEqual(json.load(resp)["status"], "closing")
                self.assertEqual(proc.wait(timeout=10), 0)

                # Lock released: a fresh App can now open the same Unicode workspace.
                reopened = App(workspace, native_host=True)
                try:
                    self.assertEqual(reopened.approved()["records"], [])
                finally:
                    reopened.invalidate(); reopened.lock.close()
            finally:
                if proc.poll() is None:
                    proc.kill()
                    proc.wait(timeout=5)
                proc.stdout.close(); proc.stderr.close()
