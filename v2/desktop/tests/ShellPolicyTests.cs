using System;
namespace NMDC.Desktop
{
    internal static class ShellPolicyTests
    {
        private static void Check(bool value) { if (!value) throw new Exception("Desktop policy assertion failed"); }
        private static void Main()
        {
            string prefix = "NMDC V2 running. Close using Exit in the app. ";
            string token = new string('a', 43);
            var origin = ShellPolicy.EngineUrl(prefix + "http://127.0.0.1:41234/#" + token);
            foreach (string invalid in new[] { "https://example.com/#"+token, "http://localhost:41234/#"+token,
                "http://127.0.0.1:80/#"+token, "http://127.0.0.1:41234/path#"+token,
                "http://user@127.0.0.1:41234/#"+token, "http://127.0.0.1:41234/#short" })
            {
                bool refused = false;
                try { ShellPolicy.EngineUrl(prefix + invalid); } catch (InvalidOperationException) { refused = true; }
                Check(refused);
            }
            Check(ShellPolicy.SameOrigin("http://127.0.0.1:41234/api/status", origin));
            foreach (string denied in new[] { "http://127.0.0.1:41235/", "https://127.0.0.1:41234/", "file:///c:/secret", "https://example.com/", "http://user@127.0.0.1:41234/" })
                Check(!ShellPolicy.SameOrigin(denied, origin));
            Check(ShellPolicy.DialogAllowed("/api/select"));
            Check(!ShellPolicy.DialogAllowed("/api/approve"));
            Check(!ShellPolicy.DialogAllowed("/api/select?path=evil"));
            Check(ShellPolicy.Quote("D:\\space path\\") == "\"D:\\space path\\\\\"");
            Check(ShellPolicy.Quote("a\"b") == "\"a\\\"b\"");
            Console.WriteLine("Desktop startup URL/origin/dialog/argument policy PASS");
        }
    }
}
