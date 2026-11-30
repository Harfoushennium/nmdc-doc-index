using System;
using System.IO;
using System.Security.Cryptography;

namespace NMDC.Desktop
{
    // Downloads never write the final name. Publish only a completed sibling file.
    internal sealed class ExportDelivery : IDisposable
    {
        internal readonly string TargetPath;
        internal readonly string TemporaryPath;
        private readonly string originalHash;
        private bool committed;

        internal static string Validate(string target, string[] protectedRoots)
        {
            if (String.IsNullOrWhiteSpace(target) || !Path.IsPathRooted(target)) throw new IOException("Choose an absolute export file path.");
            string full = Path.GetFullPath(target);
            string extension = Path.GetExtension(full).ToLowerInvariant();
            if (extension != ".xlsx" && extension != ".csv" && extension != ".json" && extension != ".zip")
                throw new IOException("Choose an Excel, CSV, JSON or ZIP export filename.");
            if (Directory.Exists(full) || !Directory.Exists(Path.GetDirectoryName(full))) throw new IOException("The export folder is unavailable.");
            // Reject aliases before the write, including junction ancestors and existing file links.
            for (string part = full; !String.IsNullOrEmpty(part); part = Path.GetDirectoryName(part))
                if ((File.Exists(part) || Directory.Exists(part)) && (File.GetAttributes(part) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Export paths cannot traverse a link or junction. Choose a separate local export folder.");
            foreach (string root in protectedRoots)
            {
                if (String.IsNullOrWhiteSpace(root)) continue;
                string normalized = Path.GetFullPath(root).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                if (String.Equals(full, normalized, StringComparison.OrdinalIgnoreCase) ||
                    full.StartsWith(normalized + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    throw new IOException("Exports must be outside DATA, the workspace and the application package.");
            }
            return full;
        }

        private static string Hash(string path)
        {
            using (var stream = File.OpenRead(path))
            using (var hash = SHA256.Create()) return Convert.ToBase64String(hash.ComputeHash(stream));
        }

        internal ExportDelivery(string target, string[] protectedRoots)
        {
            TargetPath = Validate(target, protectedRoots);
            originalHash = File.Exists(TargetPath) ? Hash(TargetPath) : null;
            TemporaryPath = Path.Combine(Path.GetDirectoryName(TargetPath), ".nmdc-export-" + Guid.NewGuid().ToString("N") + ".tmp");
        }

        internal void Commit(string[] currentProtectedRoots)
        {
            Validate(TargetPath, currentProtectedRoots);
            if (!File.Exists(TemporaryPath) || (File.GetAttributes(TemporaryPath) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("The completed temporary export is unavailable.");
            if (originalHash == null)
            {
                if (File.Exists(TargetPath)) throw new IOException("The destination changed while exporting; choose another filename.");
                File.Move(TemporaryPath, TargetPath);
            }
            else
            {
                if (!File.Exists(TargetPath) || Hash(TargetPath) != originalHash)
                    throw new IOException("The destination changed while exporting; the newer file was retained.");
                string backup = Path.Combine(Path.GetDirectoryName(TargetPath),Path.GetFileNameWithoutExtension(TargetPath)+".before-"+Guid.NewGuid().ToString("N")+Path.GetExtension(TargetPath));
                Validate(backup,currentProtectedRoots);
                File.Copy(TargetPath,backup,false);
                if(Hash(backup)!=originalHash || Hash(TargetPath)!=originalHash)
                    throw new IOException("Backup or destination changed before publication; original retained.");
                // No delete/copy fallback: failure must retain the previously valid export.
                File.Replace(TemporaryPath, TargetPath, null);
            }
            committed = true;
        }

        public void Dispose()
        {
            if (!committed)
            {
                try { if (File.Exists(TemporaryPath)) File.Delete(TemporaryPath); }
                catch (IOException) { } // A private .tmp may remain locked; it is never delivered as the export.
                catch (UnauthorizedAccessException) { }
            }
        }
    }
}
