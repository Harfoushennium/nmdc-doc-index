using System;
using System.IO;

namespace NMDC.Desktop
{
    internal static class ExportDeliveryTests
    {
        private static void Check(bool condition, string message) { if (!condition) throw new Exception(message); }
        private static void Refused(Action action)
        {
            bool refused = false;
            try { action(); } catch (IOException) { refused = true; }
            Check(refused, "Expected protected/failing delivery to be refused");
        }
        private static void Main()
        {
            string root = Path.Combine(Path.GetTempPath(), "NMDC-delivery-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            try
            {
                string data = Path.Combine(root, "DATA"), workspace = Path.Combine(root, "workspace"), package = Path.Combine(root, "package");
                foreach (string path in new[] {data, workspace, package}) Directory.CreateDirectory(path);
                string[] protectedRoots = {data, workspace, package};
                foreach (string path in protectedRoots)
                {
                    string sentinel = Path.Combine(path, "keep.xlsx"); File.WriteAllText(sentinel, "original");
                    Refused(() => { using (var d = new ExportDelivery(sentinel, protectedRoots)) { } });
                    Check(File.ReadAllText(sentinel) == "original", "Protected sentinel changed");
                }
                string target = Path.Combine(root, "Export 日本語.xlsx");
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    File.WriteAllText(d.TemporaryPath, "complete");
                    Check(!File.Exists(target), "Partial final output was visible");
                    d.Commit(protectedRoots);
                }
                Check(File.ReadAllText(target) == "complete", "New output did not publish");
                string aborted;
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    aborted = d.TemporaryPath;
                    File.WriteAllText(aborted, "partial");
                    Check(File.ReadAllText(target) == "complete", "Existing output touched during download");
                }
                Check(!File.Exists(aborted) && File.ReadAllText(target) == "complete", "Interrupted overwrite lost original");
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    File.WriteAllText(d.TemporaryPath, "replacement"); d.Commit(protectedRoots);
                }
                Check(File.ReadAllText(target) == "replacement", "Atomic overwrite failed");
                string[] backups=Directory.GetFiles(root,"*.before-*.xlsx");
                Check(backups.Length==1 && File.ReadAllText(backups[0])=="complete","Verified prior export backup missing");
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    File.WriteAllText(d.TemporaryPath, "cannot publish");
                    using (var locked = new FileStream(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                        Refused(() => d.Commit(protectedRoots));
                }
                Check(File.ReadAllText(target) == "replacement", "Locked-target failure destroyed original");
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    File.WriteAllText(d.TemporaryPath, "stale download");
                    File.WriteAllText(target, "newer external value");
                    Refused(() => d.Commit(protectedRoots));
                }
                Check(File.ReadAllText(target) == "newer external value", "Changed target was overwritten");
                using (var d = new ExportDelivery(target, protectedRoots))
                {
                    File.WriteAllText(d.TemporaryPath, "download");
                    Refused(() => d.Commit(new[] {root}));
                }
                Check(File.ReadAllText(target) == "newer external value", "Updated protected roots not checked");
                Check(Directory.GetFiles(root, ".nmdc-export-*.tmp").Length == 0, "Temporary outputs leaked");
                Console.WriteLine("Native protected destination, atomic publish/overwrite, abort, lock, changed target and revalidation PASS");
            }
            finally { Directory.Delete(root, true); }
        }
    }
}
