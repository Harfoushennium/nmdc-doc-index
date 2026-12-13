// Test-only entrypoint, compiled separately. Never included in the production host.
using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.WinForms;
namespace NMDC.Desktop
{
    internal static class NativeSmoke
    {
        [STAThread] private static void Main(string[] args)
        {
            if (args.Length != 2 || Directory.Exists(args[0])) throw new ArgumentException("Use a new isolated workspace and report file");
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            var form = new MainForm(Path.GetFullPath(args[0]));
            var timer = new Timer { Interval = 500 }; int attempts = 0; bool checking = false;
            timer.Tick += async delegate {
                if (checking) return;
                checking = true;
                try
                {
                    if (++attempts > 100) throw new TimeoutException("Native WebView2 did not reach Documents");
                    WebView2 view = null;
                    foreach (Control c in form.Controls) if (c is WebView2) view = (WebView2)c;
                    if (view == null || view.CoreWebView2 == null) return;
                    if (!(bool)typeof(MainForm).GetField("ready", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form)) return;
                    if (await view.CoreWebView2.ExecuteScriptAsync("document.readyState") != "\"complete\"") return;
                    string title = await view.CoreWebView2.ExecuteScriptAsync("document.querySelector('#title')?.textContent");
                    if (title != "\"Documents\"") return;
                    if (await view.CoreWebView2.ExecuteScriptAsync("!!document.querySelector('.welcome button.primary')") != "true") return;
                    string bridge = await view.CoreWebView2.ExecuteScriptAsync("typeof window.nmdcDesktopSelection");
                    if (bridge != "\"function\"") throw new Exception("Native dialog bridge missing");
                    string downloadBridge = await view.CoreWebView2.ExecuteScriptAsync("typeof window.nmdcDesktopSaveDownload");
                    if (downloadBridge != "\"function\"") throw new Exception("Native Save As bridge missing");
                    string flushHook = await view.CoreWebView2.ExecuteScriptAsync("typeof window.nmdcFlushPendingSaves");
                    if (flushHook != "\"function\"") throw new Exception("Frontend flush coordinator missing");
                    string closeHook = await view.CoreWebView2.ExecuteScriptAsync("typeof window.nmdcDesktopRequestClose");
                    if (closeHook != "\"function\"") throw new Exception("Native Exit coordination missing");
                    timer.Stop();
                    var flushMethod = typeof(MainForm).GetMethod("FlushFrontendSavesAsync", BindingFlags.NonPublic | BindingFlags.Instance);
                    string flushError = await (Task<string>)flushMethod.Invoke(form, null);
                    if (!string.IsNullOrEmpty(flushError)) throw new Exception("Flush roundtrip failed: " + flushError);
                    // A fetch begun before close may create sequential blobs (e.g. export + exceptions report).
                    // Both actual WebView2 events must reach OnDownload and cancel cleanly without opening Save As or hanging.
                    typeof(MainForm).GetField("closing", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, true);
                    await view.CoreWebView2.ExecuteScriptAsync("window.__lateCloseExport = null; window.nmdcDesktopSaveDownload(new Blob(['late close fixture 1'], {type:'application/json'}), 'NMDC_LATE_CLOSE_1.json', 5000).then(r => window.__lateCloseExport = r.status);");
                    string lateCloseExport = "null";
                    for (int i = 0; i < 100 && lateCloseExport == "null"; i++)
                    {
                        await Task.Delay(50);
                        lateCloseExport = await view.CoreWebView2.ExecuteScriptAsync("window.__lateCloseExport");
                    }
                    if (lateCloseExport != "\"cancelled\"") throw new Exception("First late close export was not safely cancelled: " + lateCloseExport);
                    await view.CoreWebView2.ExecuteScriptAsync("window.__lateCloseExport2 = null; window.nmdcDesktopSaveDownload(new Blob(['late close fixture 2'], {type:'application/json'}), 'NMDC_LATE_CLOSE_2.json', 5000).then(r => window.__lateCloseExport2 = r.status);");
                    string lateCloseExport2 = "null";
                    for (int i = 0; i < 100 && lateCloseExport2 == "null"; i++)
                    {
                        await Task.Delay(50);
                        lateCloseExport2 = await view.CoreWebView2.ExecuteScriptAsync("window.__lateCloseExport2");
                    }
                    if (lateCloseExport2 != "\"cancelled\"") throw new Exception("Second sequential export was not safely handled (HOME-UAT-EXPORT-01): " + lateCloseExport2);
                    // Own shutdown cleanly so EngineExited() cannot close and dispose before report write.
                    typeof(MainForm).GetField("closing", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, true);
                    var address = (Uri)typeof(MainForm).GetField("engineUrl", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form);
                    var engineProc = (Process)typeof(MainForm).GetField("engine", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form);
                    await Task.Run(() => {
                        var request = (HttpWebRequest)WebRequest.Create(new Uri(address, "/api/exit"));
                        request.Proxy = null; request.Method = "POST"; request.ContentType = "application/json"; request.Timeout = 10000;
                        request.Headers["Authorization"] = "Bearer " + address.Fragment.Substring(1);
                        request.Headers["Origin"] = address.GetLeftPart(UriPartial.Authority);
                        byte[] bytes = Encoding.UTF8.GetBytes("{}"); request.ContentLength = bytes.Length;
                        using (var s = request.GetRequestStream()) s.Write(bytes, 0, bytes.Length);
                        using (request.GetResponse()) { }
                        if (!engineProc.WaitForExit(10000)) throw new TimeoutException("Owned engine did not exit cleanly");
                    });
                    File.WriteAllText(args[1], "PASS: real WebView2 Documents, dialog/Save As/flush bridges, flush roundtrip, late-close download cancellation, authenticated owned-engine exit clean. Programmatic smoke; not physical owner UAT.");
                    typeof(MainForm).GetField("allowClose", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, true);
                    form.Close();
                }
                catch (Exception ex) { File.WriteAllText(args[1], "FAIL: " + ex.Message); Environment.ExitCode = 1; timer.Stop(); form.Dispose(); Application.Exit(); }
                finally { checking = false; }
            };
            form.Shown += delegate { timer.Start(); };
            Application.Run(form); timer.Dispose();
        }
    }
}
