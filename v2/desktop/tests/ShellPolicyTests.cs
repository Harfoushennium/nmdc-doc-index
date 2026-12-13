using System;
using System.IO;

namespace NMDC.Desktop
{
    internal static class ShellPolicyTests
    {
        private static void Check(bool value, string message)
        {
            if (!value) throw new Exception("Desktop policy assertion failed: " + message);
        }

        private static void ExpectThrows<TException>(Action action, string message) where TException : Exception
        {
            try { action(); }
            catch (TException) { return; }
            throw new Exception("Expected " + typeof(TException).Name + ": " + message);
        }

        private static void Main()
        {
            string tempRoot = Path.Combine(Path.GetTempPath(), "nmdc-policy-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);
            try
            {
                // Workspace argument parsing (default, spaces/Unicode, invalid args, existing file refusal).
                string defaultWs = Path.Combine(tempRoot, "Default WS");
                Check(ShellPolicy.ParseWorkspace(new string[0], defaultWs) == Path.GetFullPath(defaultWs), "default workspace");
                string unicodeWs = Path.Combine(tempRoot, "NMDC Space 日本語");
                Check(ShellPolicy.ParseWorkspace(new[] { "--workspace", unicodeWs }, defaultWs) == Path.GetFullPath(unicodeWs), "unicode workspace");
                ExpectThrows<ArgumentException>(() => ShellPolicy.ParseWorkspace(new[] { "--unknown" }, defaultWs), "unknown arg");
                ExpectThrows<ArgumentException>(() => ShellPolicy.ParseWorkspace(new[] { "--workspace", "   " }, defaultWs), "blank workspace");
                string filePath = Path.Combine(tempRoot, "not-a-dir.txt");
                File.WriteAllText(filePath, "x");
                ExpectThrows<ArgumentException>(() => ShellPolicy.ParseWorkspace(new[] { "--workspace", filePath }, defaultWs), "file as workspace");

                // Preflight missing vs complete required package files.
                string pkgDir = Path.Combine(tempRoot, "pkg");
                Directory.CreateDirectory(pkgDir);
                ExpectThrows<FileNotFoundException>(() => ShellPolicy.PreflightPackage(pkgDir), "empty package fails preflight");
                foreach (string name in new[] { "NMDC.Engine.exe", "Launch.exe.config", "Microsoft.Web.WebView2.Core.dll", "Microsoft.Web.WebView2.WinForms.dll", "WebView2Loader.dll" })
                    File.WriteAllText(Path.Combine(pkgDir, name), "stub");
                ShellPolicy.PreflightPackage(pkgDir);

                // Startup engine URL validation.
                string prefix = "NMDC V2 running. Close using Exit in the app. ";
                string token = new string('a', 43);
                var origin = ShellPolicy.EngineUrl(prefix + "http://127.0.0.1:41234/#" + token);
                foreach (string invalid in new[] {
                    "https://example.com/#" + token,
                    "http://localhost:41234/#" + token,
                    "http://127.0.0.1:80/#" + token,
                    "http://127.0.0.1:41234/path#" + token,
                    "http://127.0.0.1:41234/?q=1#" + token,
                    "http://user@127.0.0.1:41234/#" + token,
                    "http://127.0.0.1:41234/#short"
                })
                {
                    ExpectThrows<InvalidOperationException>(() => ShellPolicy.EngineUrl(prefix + invalid), "invalid url: " + invalid);
                }

                // Origin, document, resource, and trusted message confinement.
                Check(ShellPolicy.SameOrigin("http://127.0.0.1:41234/api/status", origin), "same origin");
                Check(ShellPolicy.IsAppDocument("http://127.0.0.1:41234/#" + token, origin), "app root allowed");
                Check(!ShellPolicy.IsAppDocument("http://127.0.0.1:41234/api/status", origin), "api nav denied");
                Check(!ShellPolicy.IsAppDocument("http://127.0.0.1:41234/?evil=1", origin), "query nav denied");
                Check(ShellPolicy.ResourceAllowed("blob:http://127.0.0.1:41234/1234", origin), "same-origin blob allowed");
                Check(!ShellPolicy.ResourceAllowed("blob:http://127.0.0.1:41235/1234", origin), "other-port blob denied");
                Check(!ShellPolicy.ResourceAllowed("https://example.com/script.js", origin), "external resource denied");
                Check(ShellPolicy.IsTrustedMessageSource("http://127.0.0.1:41234/", origin), "trusted root message source");
                Check(!ShellPolicy.IsTrustedMessageSource("http://127.0.0.1:41234/other", origin), "subpath message denied");
                Check(!ShellPolicy.IsTrustedMessageSource("https://example.com/", origin), "foreign message denied");
                foreach (string denied in new[] { "http://127.0.0.1:41235/", "https://127.0.0.1:41234/", "file:///c:/secret", "https://example.com/", "http://user@127.0.0.1:41234/" })
                    Check(!ShellPolicy.SameOrigin(denied, origin), "denied origin: " + denied);

                // Dialog allowlist & request ID validation.
                foreach (string okPath in new[] { "/api/select", "/api/source-roots", "/api/report-directory", "/api/migration-preview", "/api/migration-source", "/api/restore-copy", "/api/pick-workbook" })
                    Check(ShellPolicy.DialogAllowed(okPath), "dialog allowed: " + okPath);
                Check(!ShellPolicy.DialogAllowed("/api/approve"), "approve denied");
                Check(!ShellPolicy.DialogAllowed("/api/select?path=evil"), "query dialog denied");
                Check(ShellPolicy.IsValidRequestId("dialog-1_abc"), "valid id");
                Check(!ShellPolicy.IsValidRequestId(""), "empty id denied");
                Check(!ShellPolicy.IsValidRequestId("bad id!"), "invalid chars id denied");
                Check(!ShellPolicy.IsValidRequestId(new string('x', 81)), "oversized id denied");

                // Permission confinement: only same-origin app document MultipleAutomaticDownloads is allowed.
                Check(ShellPolicy.PermissionAllowed("MultipleAutomaticDownloads", "http://127.0.0.1:41234/", origin), "app root multi-download allowed");
                Check(ShellPolicy.PermissionAllowed("MultipleAutomaticDownloads", "http://127.0.0.1:41234/index.html", origin), "app index multi-download allowed");
                Check(!ShellPolicy.PermissionAllowed("MultipleAutomaticDownloads", "http://127.0.0.1:41234/api/export", origin), "non-document multi-download denied");
                Check(!ShellPolicy.PermissionAllowed("MultipleAutomaticDownloads", "http://127.0.0.1:41235/", origin), "wrong port multi-download denied");
                Check(!ShellPolicy.PermissionAllowed("MultipleAutomaticDownloads", "https://example.com/", origin), "foreign multi-download denied");
                Check(!ShellPolicy.PermissionAllowed("Camera", "http://127.0.0.1:41234/", origin), "camera denied");
                Check(!ShellPolicy.PermissionAllowed("ClipboardRead", "http://127.0.0.1:41234/", origin), "clipboard denied");
                Check(!ShellPolicy.PermissionAllowed("Notifications", "http://127.0.0.1:41234/", origin), "notifications denied");

                // Export download confinement & filters.
                Check(ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "NMDC Export 日本語.xlsx"), "xlsx blob allowed");
                Check(ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "NMDC_INDEX_PARTS.zip"), "zip blob allowed");
                Check(ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "NMDC_EXPORT_EXCEPTIONS.json"), "json blob allowed");
                Check(ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "NMDC_DOCUMENT_INDEX.csv"), "csv blob allowed");
                Check(!ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "payload.exe"), "exe download denied");
                Check(!ShellPolicy.DownloadAllowed("blob:http://127.0.0.1:41234/guid", origin, "page.html"), "html download denied");
                Check(!ShellPolicy.DownloadAllowed("http://127.0.0.1:41234/api/export", origin, "NMDC.xlsx"), "non-blob download denied");
                Check(!ShellPolicy.DownloadAllowed("blob:https://example.com/guid", origin, "NMDC.xlsx"), "foreign blob denied");
                Check(ShellPolicy.ExportFilterForExtension("out.xlsx").Contains("*.xlsx"), "xlsx filter");

                // Command-line quoting.
                Check(ShellPolicy.Quote("D:\\space path\\") == "\"D:\\space path\\\\\"", "trailing backslash quote");
                Check(ShellPolicy.Quote("a\"b") == "\"a\\\"b\"", "embedded quote");
                Check(ShellPolicy.Quote("C:\\日本語 Folder\\") == "\"C:\\日本語 Folder\\\\\"", "unicode quote");
                Console.WriteLine("Desktop workspace/preflight/URL/origin/dialog/download/argument policy PASS");
            }
            finally
            {
                if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true);
            }
        }
    }
}
