using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace YMM4McpPlugin
{
    internal static class JobSnapshotSafety
    {
        private static readonly Regex JobId = new(
            @"^job_[A-Za-z0-9]{8,64}$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

        internal static bool IsRestorable(string? id, string? kind, string? status, string? key)
        {
            if (id == null || !JobId.IsMatch(id) || kind != "export")
                return false;
            if (status is not ("queued" or "running" or "completed" or "failed" or "cancelled" or "interrupted"))
                return false;
            return key == null || ExportInvocationPolicy.IsValidIdempotencyKey(key);
        }

        internal static (string Content, string Version)? ReadSnapshot(string path)
            => WithSnapshotLock(path, () => ReadSnapshotCore(path));

        private static (string Content, string Version)? ReadSnapshotCore(string path)
        {
            try
            {
                string content = File.ReadAllText(path);
                return (content, SnapshotVersion(content));
            }
            catch (FileNotFoundException) { return null; }
            catch (DirectoryNotFoundException) { return null; }
        }

        private static string SnapshotVersion(string content) =>
            Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(content)));

        internal static (string? WrittenVersion, string? ConflictingContent) TryWriteAtomic(
            string path, string content, string? expectedVersion)
        {
            string nextVersion = SnapshotVersion(content);
            // Unique temp files prevent a previous failed write from corrupting
            // the next snapshot. The caller serializes snapshot generation/writes.
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temp, content);
                return WithSnapshotLock<(string?, string?)>(path, () =>
                {
                    // The current file must match the state used to build
                    // this registry. Serializing moves alone loses jobs.
                    var current = ReadSnapshotCore(path);
                    if (current?.Version != expectedVersion)
                        return (null, current?.Content);
                    File.Move(temp, path, overwrite: true);
                    return (nextVersion, null);
                });
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch { /* Preserve the original write error. */ }
            }
        }

        private static T WithSnapshotLock<T>(string path, Func<T> operation)
        {
            // Windows can refuse File.Move while another process is reading
            // the destination. Coordinate readers as well as replacements.
            string fullPath = Path.GetFullPath(path);
            if (OperatingSystem.IsWindows())
                fullPath = fullPath.ToUpperInvariant();
            string mutexName = "YMM4McpJobSnapshot_" + SnapshotVersion(fullPath);
            // Different login sessions of this user share the same jobs.json.
            using var mutex = new Mutex(mutexName, new NamedWaitHandleOptions
            {
                CurrentUserOnly = true,
                CurrentSessionOnly = false
            });
            bool acquired = false;
            try
            {
                try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(30)); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired)
                    throw new IOException("Timed out waiting to access the job snapshot.");
                return operation();
            }
            finally
            {
                if (acquired)
                    mutex.ReleaseMutex();
            }
        }
    }
}
