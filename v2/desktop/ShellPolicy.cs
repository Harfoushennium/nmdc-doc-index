using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace NMDC.Desktop
{
    internal static class ShellPolicy
    {
        private static readonly string[] RequiredPackageFiles = new[]
        {
            "NMDC.Engine.exe",
            "Launch.exe.config",
            "Microsoft.Web.WebView2.Core.dll",
            "Microsoft.Web.WebView2.WinForms.dll",
            "WebView2Loader.dll"
        };

        private static readonly string[] AllowedExportExtensions = new[] { ".xlsx", ".csv", ".json", ".zip" };

        internal static string ParseWorkspace(string[] args, string defaultWorkspace)
        {
            string target;
            if (args == null || args.Length == 0)
            {
                target = defaultWorkspace;
            }
            else if (args.Length == 2 && args[0] == "--workspace")
            {
                target = args[1];
            }
            else
            {
                throw new ArgumentException("Use Launch.exe or Launch.exe --workspace \"isolated folder\".");
            }
            if (string.IsNullOrWhiteSpace(target) || target.IndexOf('\0') >= 0)
                throw new ArgumentException("Workspace folder path cannot be empty or invalid.");
            string full = Path.GetFullPath(target);
            if (File.Exists(full))
                throw new ArgumentException("Workspace path points to an existing file. Choose a folder path.");
            return full;
        }

        internal static void PreflightPackage(string baseDirectory)
        {
            if (string.IsNullOrWhiteSpace(baseDirectory) || !Directory.Exists(baseDirectory))
                throw new DirectoryNotFoundException("Application package folder could not be accessed.");
            var missing = new List<string>();
            foreach (string name in RequiredPackageFiles)
            {
                if (!File.Exists(Path.Combine(baseDirectory, name)))
                    missing.Add(name);
            }
            if (missing.Count > 0)
                throw new FileNotFoundException("Incomplete desktop package. Missing required file(s): " + string.Join(", ", missing) + ". Extract the complete portable ZIP into a new folder.");
        }

        internal static Uri EngineUrl(string line)
        {
            const string prefix = "NMDC V2 running. Close using Exit in the app. ";
            Uri url;
            if (line == null || !line.StartsWith(prefix, StringComparison.Ordinal) ||
                !Uri.TryCreate(line.Substring(prefix.Length), UriKind.Absolute, out url) ||
                url.Scheme != "http" || url.Host != "127.0.0.1" || url.IsDefaultPort ||
                url.UserInfo.Length != 0 || url.AbsolutePath != "/" || url.Query.Length != 0 ||
                !Regex.IsMatch(url.Fragment, "^#[A-Za-z0-9_-]{32,128}$"))
                throw new InvalidOperationException("The local engine did not provide a valid startup address.");
            return url;
        }

        internal static bool SameOrigin(string candidate, Uri origin)
        {
            Uri url;
            return origin != null && Uri.TryCreate(candidate, UriKind.Absolute, out url) &&
                url.Scheme == origin.Scheme && url.Host == origin.Host && url.Port == origin.Port &&
                url.UserInfo.Length == 0;
        }

        internal static bool IsAppDocument(string candidate, Uri origin)
        {
            Uri url;
            return SameOrigin(candidate, origin) && Uri.TryCreate(candidate, UriKind.Absolute, out url) &&
                (url.AbsolutePath == "/" || url.AbsolutePath == "/index.html") &&
                string.IsNullOrEmpty(url.Query);
        }

        internal static bool ResourceAllowed(string candidate, Uri origin)
        {
            if (origin == null || string.IsNullOrEmpty(candidate)) return false;
            return SameOrigin(candidate, origin) ||
                candidate.StartsWith("blob:" + origin.GetLeftPart(UriPartial.Authority) + "/", StringComparison.Ordinal);
        }

        internal static bool IsTrustedMessageSource(string source, Uri origin)
        {
            Uri url;
            return SameOrigin(source, origin) && Uri.TryCreate(source, UriKind.Absolute, out url) &&
                url.AbsolutePath == "/" && string.IsNullOrEmpty(url.Query);
        }

        internal static bool DialogAllowed(string path)
        {
            return path == "/api/select" || path == "/api/source-roots" || path == "/api/report-directory" ||
                path == "/api/migration-preview" || path == "/api/migration-source" ||
                path == "/api/restore-copy" || path == "/api/pick-workbook";
        }

        internal static bool IsValidRequestId(string id)
        {
            return !string.IsNullOrEmpty(id) && Regex.IsMatch(id, "^[A-Za-z0-9_-]{1,80}$");
        }

        internal static bool PermissionAllowed(string permissionKindName, string uri, Uri origin)
        {
            return string.Equals(permissionKindName, "MultipleAutomaticDownloads", StringComparison.Ordinal) &&
                IsAppDocument(uri, origin);
        }

        internal static bool DownloadAllowed(string uri, Uri origin, string suggestedFileName)
        {
            if (origin == null || string.IsNullOrEmpty(uri) || string.IsNullOrWhiteSpace(suggestedFileName))
                return false;
            if (!uri.StartsWith("blob:" + origin.GetLeftPart(UriPartial.Authority) + "/", StringComparison.Ordinal))
                return false;
            string name = Path.GetFileName(suggestedFileName);
            if (string.IsNullOrWhiteSpace(name) || name.IndexOf('\0') >= 0) return false;
            string ext = Path.GetExtension(name).ToLowerInvariant();
            foreach (string allowed in AllowedExportExtensions)
            {
                if (ext == allowed) return true;
            }
            return false;
        }

        internal static string ExportFilterForExtension(string fileName)
        {
            string ext = Path.GetExtension(fileName ?? "").ToLowerInvariant();
            if (ext == ".xlsx") return "Excel workbook (*.xlsx)|*.xlsx";
            if (ext == ".csv") return "CSV file (*.csv)|*.csv";
            if (ext == ".json") return "JSON file (*.json)|*.json";
            if (ext == ".zip") return "ZIP archive (*.zip)|*.zip";
            return "Export file (*.*)|*.*";
        }

        // CommandLineToArgvW-compatible quoting, including trailing backslashes.
        internal static string Quote(string value)
        {
            var result = new StringBuilder("\"");
            int slashes = 0;
            foreach (char c in value)
            {
                if (c == '\\') { slashes++; continue; }
                result.Append('\\', c == '"' ? slashes * 2 + 1 : slashes);
                result.Append(c); slashes = 0;
            }
            result.Append('\\', slashes * 2);
            return result.Append('"').ToString();
        }
    }
}
