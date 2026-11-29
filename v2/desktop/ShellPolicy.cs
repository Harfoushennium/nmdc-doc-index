using System;
using System.Text;

namespace NMDC.Desktop
{
    internal static class ShellPolicy
    {
        internal static Uri EngineUrl(string line)
        {
            const string prefix = "NMDC V2 running. Close using Exit in the app. ";
            Uri url;
            if (line == null || !line.StartsWith(prefix, StringComparison.Ordinal) ||
                !Uri.TryCreate(line.Substring(prefix.Length), UriKind.Absolute, out url) ||
                url.Scheme != "http" || url.Host != "127.0.0.1" || url.IsDefaultPort ||
                url.UserInfo.Length != 0 || url.AbsolutePath != "/" || url.Query.Length != 0 ||
                !System.Text.RegularExpressions.Regex.IsMatch(url.Fragment, "^#[A-Za-z0-9_-]{32,128}$"))
                throw new InvalidOperationException("The local engine did not provide a valid startup address.");
            return url;
        }

        internal static bool SameOrigin(string candidate, Uri origin)
        {
            Uri url;
            return Uri.TryCreate(candidate, UriKind.Absolute, out url) &&
                url.Scheme == origin.Scheme && url.Host == origin.Host && url.Port == origin.Port &&
                url.UserInfo.Length == 0;
        }

        internal static bool DialogAllowed(string path)
        {
            return path == "/api/select" || path == "/api/report-directory" ||
                path == "/api/migration-preview" || path == "/api/migration-source" ||
                path == "/api/restore-copy";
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
