using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

#if NATIVE_SMOKE
[assembly: System.Reflection.AssemblyMetadata("NMDCDesktopHostKind", "NMDC-DESKTOP-HOST-KIND:TEST_ONLY")]
#else
[assembly: System.Reflection.AssemblyMetadata("NMDCDesktopHostKind", "NMDC-DESKTOP-HOST-KIND:CANDIDATE")]
#endif

namespace NMDC.Desktop
{
    internal static class Program
    {
        [STAThread] private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try
            {
                string defaultWorkspace = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NMDCIndexV2");
                string workspace = ShellPolicy.ParseWorkspace(args, defaultWorkspace);
                Application.Run(new MainForm(workspace));
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "NMDC Document Index — startup", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }
    }

    internal sealed class MainForm : Form
    {
        private readonly string workspace;
        private readonly WebView2 view = new WebView2 { Dock = DockStyle.Fill };
        private readonly Label loading = new Label { Dock = DockStyle.Fill, Text = "Starting NMDC Document Index…", TextAlign = ContentAlignment.MiddleCenter };
        private readonly JavaScriptSerializer json = new JavaScriptSerializer { MaxJsonLength = 16384 };
        private readonly object stderrLock = new object();
        private readonly List<string> stderrLines = new List<string>();
        private Process engine;
        private EngineJob job;
        private Uri engineUrl;
        private bool ready, closing, allowClose, pickerOpen;
        private int activeDownloads;
        private readonly Dictionary<string,string> deliveredExports = new Dictionary<string,string>();
        private TaskCompletionSource<string> pendingFlush;
        private string pendingFlushId;

        internal MainForm(string selectedWorkspace)
        {
            workspace = selectedWorkspace;
            Text = "NMDC Document Index";
            AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(850, 580);
            Size = new Size(1280, 850);
            StartPosition = FormStartPosition.CenterScreen;
            Controls.Add(view); Controls.Add(loading); loading.BringToFront();
            Shown += async delegate { await StartAsync(); };
            FormClosing += OnClosing;
            FormClosed += delegate { if (job != null) job.Dispose(); view.Dispose(); if (engine != null) engine.Dispose(); };
        }

        private string StartupFailureReason()
        {
            lock (stderrLock)
            {
                string combined = string.Join(" ", stderrLines);
                if (combined.IndexOf("already", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    combined.IndexOf("lock", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    combined.IndexOf("another", StringComparison.OrdinalIgnoreCase) >= 0)
                    return "The workspace is already open in another NMDC Document Index instance. Close that instance using Exit and retry.";
            }
            return "The local engine could not open the workspace. Close any other instance using this workspace and retry.";
        }

        private void PostMessageSafe(object payload)
        {
            if (IsDisposed) return;
            if (InvokeRequired)
            {
                try { BeginInvoke((Action)(() => PostMessageSafe(payload))); }
                catch (Exception) { }
                return;
            }
            if (IsDisposed || view.CoreWebView2 == null) return;
            try { view.CoreWebView2.PostWebMessageAsJson(json.Serialize(payload)); }
            catch (Exception) { }
        }

        private async Task StartAsync()
        {
            try
            {
                // Fail before starting a writable engine if package files or Evergreen WebView2 Runtime are unavailable.
                ShellPolicy.PreflightPackage(AppDomain.CurrentDomain.BaseDirectory);
                string runtimeVersion;
                try
                {
                    runtimeVersion = CoreWebView2Environment.GetAvailableBrowserVersionString();
                }
                catch (Exception)
                {
                    throw new InvalidOperationException("Microsoft Edge WebView2 Runtime is not installed on this PC.");
                }
                if (string.IsNullOrWhiteSpace(runtimeVersion))
                    throw new InvalidOperationException("Microsoft Edge WebView2 Runtime is unavailable on this PC.");

                string executable = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "NMDC.Engine.exe");
                var start = new ProcessStartInfo(executable, "--workspace " + ShellPolicy.Quote(workspace) + " --no-browser --native-host")
                {
                    UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true,
                    RedirectStandardError = true, WorkingDirectory = AppDomain.CurrentDomain.BaseDirectory
                };
                // Diagnostic process output is private and is never shown as a URL/token in the window.
                engine = new Process { StartInfo = start, EnableRaisingEvents = true };
                engine.Start();
                engine.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs ev)
                {
                    if (string.IsNullOrEmpty(ev.Data)) return;
                    lock (stderrLock) { if (stderrLines.Count < 8) stderrLines.Add(ev.Data); }
                };
                engine.BeginErrorReadLine();
                job = new EngineJob(engine);
                Task<string> address = engine.StandardOutput.ReadLineAsync();
                if (await Task.WhenAny(address, Task.Delay(30000)) != address)
                    throw new TimeoutException("The local engine did not start within 30 seconds. Close this window and retry the isolated workspace.");
                string line = await address;
                if (line == null) throw new InvalidOperationException(StartupFailureReason());
                engineUrl = ShellPolicy.EngineUrl(line);
                engine.Exited += delegate { if (!IsDisposed && IsHandleCreated) BeginInvoke((Action)EngineExited); };
                if (engine.HasExited) throw new InvalidOperationException(StartupFailureReason());

                // Profile data is kept alongside the owner's local app data, never inside the portable package or DATA.
                string profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NMDCIndexV2-WebView", ProfileKey(workspace));
                Directory.CreateDirectory(profile);
                var environment = await CoreWebView2Environment.CreateAsync(null, profile);
                await view.EnsureCoreWebView2Async(environment);
                view.CoreWebView2.Settings.AreDevToolsEnabled = false;
                view.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                view.CoreWebView2.Settings.IsStatusBarEnabled = false;
                view.CoreWebView2.Settings.AreBrowserAcceleratorKeysEnabled = false;
                view.CoreWebView2.Settings.AreHostObjectsAllowed = false;
                view.CoreWebView2.Settings.IsBuiltInErrorPageEnabled = false;
                view.CoreWebView2.NavigationStarting += delegate(object sender, CoreWebView2NavigationStartingEventArgs e)
                { if (!ShellPolicy.IsAppDocument(e.Uri, engineUrl)) e.Cancel = true; };
                view.CoreWebView2.FrameNavigationStarting += delegate(object sender, CoreWebView2NavigationStartingEventArgs e) { e.Cancel = true; };
                view.CoreWebView2.NewWindowRequested += delegate(object sender, CoreWebView2NewWindowRequestedEventArgs e) { e.Handled = true; };
                view.CoreWebView2.PermissionRequested += delegate(object sender, CoreWebView2PermissionRequestedEventArgs e)
                {
                    e.State = ShellPolicy.PermissionAllowed(e.PermissionKind.ToString(), e.Uri, engineUrl)
                        ? CoreWebView2PermissionState.Allow
                        : CoreWebView2PermissionState.Deny;
                    e.Handled = true;
                };
                view.CoreWebView2.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
                view.CoreWebView2.WebResourceRequested += delegate(object sender, CoreWebView2WebResourceRequestedEventArgs e)
                {
                    // Generated export blobs are local browser data, never external resource requests.
                    if (!ShellPolicy.ResourceAllowed(e.Request.Uri, engineUrl))
                        e.Response = view.CoreWebView2.Environment.CreateWebResourceResponse(new MemoryStream(), 403, "External requests blocked", "Content-Type: text/plain");
                };
                view.CoreWebView2.WebMessageReceived += OnMessage;
                view.CoreWebView2.DownloadStarting += OnDownload;
                view.CoreWebView2.ProcessFailed += delegate
                {
                    ready = false;
                    if (pendingFlush != null)
                        pendingFlush.TrySetResult("The embedded window stopped before pending saves could be confirmed.");
                    loading.Text = "The embedded window stopped. Close this window and reopen the app. Your saved workspace is retained.";
                    loading.Visible = true;
                    loading.BringToFront();
                };
                view.CoreWebView2.NavigationCompleted += delegate(object sender, CoreWebView2NavigationCompletedEventArgs e)
                {
                    if (e.IsSuccess) { ready = true; loading.Visible = false; }
                    else { loading.Text = "The local interface could not load. Close the application and retry."; }
                };
                view.CoreWebView2.Navigate(engineUrl.AbsoluteUri);
            }
            catch (Exception ex)
            {
                closing = true;
                if (engine != null && !engine.HasExited) { if (job != null) job.Dispose(); else engine.Kill(); }
                MessageBox.Show(this, "Could not start NMDC Document Index.\n\n" + ex.Message +
                    "\n\nThis application requires .NET Framework 4.7.2+ and Microsoft Edge WebView2 Runtime, as does the bathymetry desktop app. No runtime is installed automatically. Keep the full extracted package together.",
                    "NMDC Document Index", MessageBoxButtons.OK, MessageBoxIcon.Error);
                allowClose = true; Close();
            }
        }

        private static string ProfileKey(string path)
        {
            using (var hash = System.Security.Cryptography.SHA256.Create())
                return BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(Path.GetFullPath(path).ToUpperInvariant()))).Replace("-", "");
        }

        private void OnMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (!ready || !ShellPolicy.IsTrustedMessageSource(e.Source, engineUrl)) return;
            string id = "";
            bool acquiredPicker = false;
            try
            {
                var request = json.Deserialize<Dictionary<string, object>>(e.WebMessageAsJson);
                if (request == null) return;
                object rawId;
                if (request.TryGetValue("id", out rawId)) id = rawId as string ?? "";
                if (!ShellPolicy.IsValidRequestId(id)) return;
                object rawType;
                if (request.TryGetValue("type", out rawType) && (rawType as string) == "request-close")
                {
                    if (request.Count == 2) BeginInvoke((Action)(() => Close()));
                    return;
                }
                if (request.TryGetValue("type", out rawType) && (rawType as string) == "flush-saves-result")
                {
                    if (pendingFlush != null && id == pendingFlushId)
                    {
                        object rawOk, rawErr;
                        bool ok = request.TryGetValue("ok", out rawOk) && rawOk is bool && (bool)rawOk;
                        string err = request.TryGetValue("error", out rawErr) ? (rawErr as string ?? "") : "";
                        pendingFlush.TrySetResult(ok ? "" : (string.IsNullOrWhiteSpace(err) ? "Pending saves did not complete." : err));
                    }
                    return;
                }
                if (closing)
                {
                    PostMessageSafe(new { id = id, error = "The application is closing. Retry after reopening it." });
                    return;
                }
                if (request.TryGetValue("type", out rawType) && (rawType as string) == "open-delivered-export")
                {
                    object rawReceipt,rawAction;
                    string receipt=request.TryGetValue("receipt",out rawReceipt)?rawReceipt as string:"";
                    string action=request.TryGetValue("action",out rawAction)?rawAction as string:"";
                    string target;
                    if(request.Count!=4 || String.IsNullOrEmpty(receipt) || !deliveredExports.TryGetValue(receipt,out target))
                        throw new IOException("Unknown completed export.");
                    ExportDelivery.Validate(target,ProtectedExportRoots());
                    if(!File.Exists(target))throw new IOException("The delivered export no longer exists.");
                    if(action=="folder")Process.Start(new ProcessStartInfo(Path.GetDirectoryName(target)){UseShellExecute=true});
                    else if(action=="open" && Path.GetExtension(target).Equals(".xlsx",StringComparison.OrdinalIgnoreCase))
                        Process.Start(new ProcessStartInfo(target){UseShellExecute=true});
                    else throw new IOException("Unsupported export action.");
                    return;
                }
                object rawPath;
                string path = request.TryGetValue("path", out rawPath) ? rawPath as string : null;
                if (request.Count != 2 || !ShellPolicy.DialogAllowed(path))
                {
                    PostMessageSafe(new { id = id, error = "Unsupported desktop request." });
                    return;
                }
                if (pickerOpen)
                {
                    PostMessageSafe(new { id = id, error = "A native dialog is already open. Complete or cancel it first." });
                    return;
                }
                pickerOpen = true;
                acquiredPicker = true;
                string selected = "";
                if (path == "/api/restore-copy" || path == "/api/pick-workbook")
                {
                    using (var dialog = new OpenFileDialog
                    {
                        Title = path == "/api/pick-workbook" ? "Inspect existing NMDC workbook" : "Select verified NMDC recovery ZIP",
                        Filter = path == "/api/pick-workbook" ? "Excel workbooks (*.xlsx, *.xlsm)|*.xlsx;*.xlsm" : "Recovery bundle (*.zip)|*.zip",
                        CheckFileExists = true,
                        CheckPathExists = true,
                        Multiselect = false,
                        RestoreDirectory = true
                    })
                        if (dialog.ShowDialog(this) == DialogResult.OK) selected = dialog.FileName;
                }
                else
                {
                    var titles = new Dictionary<string, string> {
                        {"/api/select", "Select NMDC DATA folder"},
                        {"/api/source-roots", "Select read-only source folder to add"},
                        {"/api/report-directory", "Select report parent outside project and workspace"},
                        {"/api/migration-preview", "Select legacy package for read-only preview"},
                        {"/api/migration-source", "Select moved NMDC DATA folder"}
                    };
                    using (var dialog = new FolderBrowserDialog
                    {
                        Description = titles[path],
                        ShowNewFolderButton = (path == "/api/report-directory")
                    })
                        if (dialog.ShowDialog(this) == DialogResult.OK) selected = dialog.SelectedPath;
                }
                PostMessageSafe(new { id = id, selected_path = selected });
            }
            catch (Exception)
            {
                if (ShellPolicy.IsValidRequestId(id))
                    PostMessageSafe(new { id = id, error = "The native selection could not be completed." });
            }
            finally
            {
                if (acquiredPicker) pickerOpen = false;
            }
        }

        private void OnDownload(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            // Export code creates same-origin blob downloads after engine preflight/consent.
            string uri = e.DownloadOperation.Uri;
            string suggestedName = Path.GetFileName(e.ResultFilePath ?? "");
            if (closing)
            {
                e.Cancel = true;
                e.Handled = true;
                NotifyDownload("cancelled", uri, suggestedName, "The application is closing; no export was delivered.");
                return;
            }
            if (!ShellPolicy.DownloadAllowed(uri, engineUrl, suggestedName))
            {
                e.Cancel = true;
                e.Handled = true;
                return;
            }
            if (pickerOpen)
            {
                e.Cancel = true;
                e.Handled = true;
                NotifyDownload("failed", uri, suggestedName, "Another dialog is already open. Complete or cancel it first.");
                return;
            }
            pickerOpen = true;
            try
            {
                using (e.GetDeferral())
                {
                    string ext = Path.GetExtension(suggestedName).TrimStart('.');
                    using (var dialog = new SaveFileDialog
                    {
                        Title = "Save NMDC export",
                        FileName = suggestedName,
                        Filter = ShellPolicy.ExportFilterForExtension(suggestedName),
                        DefaultExt = ext,
                        AddExtension = true,
                        OverwritePrompt = true,
                        ValidateNames = true,
                        RestoreDirectory = true
                    })
                    {
                        if (dialog.ShowDialog(this) != DialogResult.OK)
                        {
                            e.Cancel = true;
                            e.Handled = true;
                            NotifyDownload("cancelled", uri, suggestedName, "");
                            return;
                        }
                        var delivery = new ExportDelivery(dialog.FileName, ProtectedExportRoots());
                        e.ResultFilePath = delivery.TemporaryPath;
                        e.Handled = true;
                        var operation = e.DownloadOperation;
                        activeDownloads++;
                        bool finished = false;
                        operation.StateChanged += delegate
                        {
                            if (finished || (operation.State != CoreWebView2DownloadState.Completed && operation.State != CoreWebView2DownloadState.Interrupted)) return;
                            finished = true;
                            try
                            {
                                if (operation.State == CoreWebView2DownloadState.Interrupted)
                                    throw new IOException("Export download was interrupted (" + operation.InterruptReason + ").");
                                delivery.Commit(ProtectedExportRoots());
                                string receipt=Guid.NewGuid().ToString("N");
                                deliveredExports[receipt]=delivery.TargetPath;
                                string auditWarning="";
                                try { EngineRequest("POST","/api/export-delivered",json.Serialize(new {path=delivery.TargetPath})); }
                                catch(Exception) { auditWarning="File saved, but delivery history could not be recorded."; }
                                NotifyDownload("completed",uri,Path.GetFileName(delivery.TargetPath),auditWarning,receipt);
                            }
                            catch (Exception ex)
                            {
                                NotifyDownload("failed", uri, Path.GetFileName(delivery.TargetPath), ex.Message + " The previous destination was retained.");
                            }
                            finally { activeDownloads--; delivery.Dispose(); }
                        };
                    }
                }
            }
            catch (Exception ex)
            {
                e.Cancel = true;
                e.Handled = true;
                NotifyDownload("failed", uri, suggestedName, ex.Message);
            }
            finally { pickerOpen = false; }
        }

        private string[] ProtectedExportRoots()
        {
            // Read current engine configuration at selection AND delivery; never trust a cached UI path.
            var data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(EngineRequest("GET", "/api/export-protection", null));
            object rawRoots;
            if(data==null || !data.TryGetValue("roots",out rawRoots) || !(rawRoots is System.Collections.IEnumerable) || rawRoots is string)
                throw new IOException("Could not verify protected source paths.");
            var roots=new List<string>{workspace,AppDomain.CurrentDomain.BaseDirectory,
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"NMDCIndexV2-WebView")};
            foreach(object root in (System.Collections.IEnumerable)rawRoots)
                if(root is string && !String.IsNullOrWhiteSpace((string)root))roots.Add((string)root);
            return roots.ToArray();
        }

        private void NotifyDownload(string status, string uri, string filename, string error, string receipt = "")
        {
            PostMessageSafe(new
            {
                type = "export-download",
                status = status,
                uri = uri,
                filename = filename,
                receipt = receipt,
                error = error
            });
        }

        private void EngineExited()
        {
            // When OnClosing or StartAsync error handling owns shutdown, let it finish cleanly without racing Dispose().
            if (closing) return;
            if (ready && engine != null && engine.HasExited && engine.ExitCode != 0)
                MessageBox.Show(this, "The local engine stopped unexpectedly. Reopen this workspace to recover; no new update is approved automatically.", "NMDC Document Index", MessageBoxButtons.OK, MessageBoxIcon.Error);
            allowClose = true; Close();
        }

        private string EngineRequest(string method, string path, string body)
        {
            var request = (HttpWebRequest)WebRequest.Create(new Uri(engineUrl, path));
            request.Method = method;
            request.Proxy = null;
            request.Headers["Authorization"] = "Bearer " + engineUrl.Fragment.Substring(1);
            request.Headers["Origin"] = engineUrl.GetLeftPart(UriPartial.Authority);
            request.Timeout = 10000;
            if (body != null)
            {
                request.ContentType = "application/json";
                byte[] data = Encoding.UTF8.GetBytes(body);
                request.ContentLength = data.Length;
                using (var stream = request.GetRequestStream()) stream.Write(data, 0, data.Length);
            }
            using (var response = request.GetResponse())
            using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
                return reader.ReadToEnd();
        }

        private bool IsEngineJobRunning()
        {
            string raw = EngineRequest("GET", "/api/status", null);
            var statusJson = new JavaScriptSerializer();
            var data = statusJson.Deserialize<Dictionary<string, object>>(raw);
            if (data == null || !data.ContainsKey("job")) return false;
            var jobObj = data["job"] as Dictionary<string, object>;
            if (jobObj == null || !jobObj.ContainsKey("status")) return false;
            return string.Equals(jobObj["status"] as string, "running", StringComparison.OrdinalIgnoreCase);
        }

        private async Task<string> FlushFrontendSavesAsync()
        {
            if (!ready || view.CoreWebView2 == null) return "";
            pendingFlushId = "flush-" + Guid.NewGuid().ToString("N");
            pendingFlush = new TaskCompletionSource<string>();
            try
            {
                PostMessageSafe(new { type = "flush-saves", id = pendingFlushId });
                Task completed = await Task.WhenAny(pendingFlush.Task, Task.Delay(10000));
                if (completed != pendingFlush.Task)
                    return "Timed out waiting for pending review saves to finish.";
                return await pendingFlush.Task;
            }
            catch (Exception)
            {
                return "Could not confirm pending review saves finished.";
            }
            finally
            {
                pendingFlush = null;
                pendingFlushId = null;
            }
        }

        private async void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (allowClose || engine == null || engine.HasExited) return;
            e.Cancel = true;
            if (closing || engineUrl == null) return;
            if (activeDownloads != 0)
            {
                MessageBox.Show(this, "Wait for the export to finish or fail before closing NMDC Document Index.", "Export in progress", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (pickerOpen)
            {
                MessageBox.Show(this, "Complete or cancel the open file/folder dialog before closing NMDC Document Index.", "Dialog open", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            closing = true;
            view.Enabled = false; // Freeze physical editing before the first asynchronous save barrier.
            try
            {
                // 1. Coordinate with frontend draftQueue & flagQueue before closing so queued edits are never lost.
                string flushError = await FlushFrontendSavesAsync();
                if (!string.IsNullOrEmpty(flushError))
                {
                    closing = false;
                    MessageBox.Show(this, "Close was cancelled so pending review edits are not lost.\n\n" + flushError, "Pending saves not complete", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2. Check authoritative engine status; safely cancel & wait for a running scan or refuse close.
                bool running = await Task.Run(() => !engine.HasExited && IsEngineJobRunning());
                if (running)
                {
                    if (MessageBox.Show(this, "A scan is currently running. Click Yes to request safe cancellation and wait for the next safe boundary before closing, or No to keep NMDC Document Index open.", "Scan in progress", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    {
                        closing = false;
                        return;
                    }
                    bool stopped = await Task.Run(() => {
                        try { EngineRequest("POST", "/api/cancel", "{}"); }
                        catch (Exception)
                        {
                            // The scan may have completed naturally while the confirmation dialog was open.
                            if (engine.HasExited) return true;
                            try { if (!IsEngineJobRunning()) return true; } catch (Exception) { }
                            return false;
                        }
                        var deadline = DateTime.UtcNow.AddSeconds(20);
                        while (DateTime.UtcNow < deadline)
                        {
                            if (engine.HasExited || !IsEngineJobRunning()) return true;
                            System.Threading.Thread.Sleep(250);
                        }
                        return engine.HasExited || !IsEngineJobRunning();
                    });
                    if (!stopped)
                    {
                        closing = false;
                        MessageBox.Show(this, "The active scan is finishing a safe checkpoint and cannot be stopped yet. Wait for it to finish and close again.", "Scan finishing safely", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                }
                else
                {
                    if (MessageBox.Show(this, "Close NMDC Document Index? Saved drafts and flag decisions are retained.", "Close application", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    {
                        closing = false;
                        return;
                    }
                }

                // 3. Request graceful engine exit and wait cleanly; never force-kill during normal operation.
                if (activeDownloads != 0 || pickerOpen) throw new IOException("Export or selection is still active.");
                await Task.Run(() => {
                    if (!engine.HasExited) EngineRequest("POST", "/api/exit", "{}");
                    if (!engine.WaitForExit(10000)) throw new TimeoutException("Engine shutdown is still in progress. Retry closing after it completes.");
                });
                allowClose = true; Close();
            }
            catch (Exception)
            {
                closing = false;
                MessageBox.Show(this, "The application is busy or a scan is still running. Cancel the scan and wait for completion before closing.", "Application still running", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            finally { if (!allowClose && !IsDisposed) view.Enabled = true; }
        }
    }
}
