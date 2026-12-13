using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;

namespace YMM4McpPlugin
{
    internal static class EditCheckpointSafety
    {
        internal const int MaxBindings = 5000;

        internal static Dictionary<string, string> ParseRollbackRevisions(
            System.Text.Json.JsonElement revisions, IReadOnlyCollection<string> itemIds)
        {
            if (itemIds.Count == 0 || revisions.ValueKind != System.Text.Json.JsonValueKind.Object)
                throw new ArgumentException("Rollback requires expected_revisions for every item ID");
            var expected = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var property in revisions.EnumerateObject())
            {
                string? revision = property.Value.ValueKind == System.Text.Json.JsonValueKind.String
                    ? property.Value.GetString() : null;
                if (string.IsNullOrWhiteSpace(revision) || revision.Length > 256 ||
                    revision.Trim() != revision || revision.Any(char.IsControl) ||
                    !expected.TryAdd(property.Name, revision))
                    throw new ArgumentException("Rollback revisions must be unambiguous nonempty strings");
            }
            if (expected.Count != itemIds.Count || !itemIds.All(expected.ContainsKey))
                throw new ArgumentException("Rollback revision keys must match the requested item IDs");
            return expected;
        }

        internal static void ValidateBinding(string logicalId, string itemId, HashSet<string> seenLogicalIds)
        {
            static bool Invalid(string value) =>
                string.IsNullOrWhiteSpace(value) || value.Length > 512 ||
                value.Trim() != value || value.Any(char.IsControl);

            if (Invalid(logicalId) || Invalid(itemId))
                throw new ArgumentException("binding id and item_id must be nonempty, unambiguous identifiers");
            if (!seenLogicalIds.Add(logicalId))
                throw new ArgumentException("duplicate logical binding id: " + logicalId);
        }

        // Reconcile may extend a partially applied plan, or replace a bound item
        // that has been deleted. Never remap a binding while its old native item
        // still exists. Proposed native IDs and any supplied revisions must
        // agree with the live timeline.
        internal static bool CompatibleBindingUpdate(
            IEnumerable<(string Id, string ItemId, string? Revision)> previous,
            IEnumerable<(string Id, string ItemId, string? Revision)> proposed,
            IReadOnlyCollection<(string ItemId, string Revision)>? liveItems)
        {
            if (previous == null || proposed == null || liveItems == null)
                return false;
            var live = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var (itemId, revision) in liveItems)
            {
                if (string.IsNullOrWhiteSpace(itemId) || !live.TryAdd(itemId, revision))
                    return false;
            }
            var incoming = new Dictionary<string, (string ItemId, string? Revision)>(StringComparer.Ordinal);
            var claimedItems = new HashSet<string>(StringComparer.Ordinal);
            foreach (var item in proposed)
            {
                if (!live.TryGetValue(item.ItemId, out var revision) || !claimedItems.Add(item.ItemId)
                    || !incoming.TryAdd(item.Id, (item.ItemId, item.Revision)))
                    return false;
                // Legacy writes may omit the revision. A supplied value must
                // prove freshness even when it matches the previous record.
                if (item.Revision != null && (string.IsNullOrWhiteSpace(revision)
                    || !string.Equals(item.Revision, revision, StringComparison.Ordinal)))
                    return false;
            }
            var oldIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var item in previous)
            {
                if (!oldIds.Add(item.Id)) return false;
                if (live.ContainsKey(item.ItemId))
                {
                    if (!incoming.TryGetValue(item.Id, out var next)
                        || !string.Equals(next.ItemId, item.ItemId, StringComparison.Ordinal)
                        || !string.Equals(next.Revision, item.Revision, StringComparison.Ordinal))
                        return false;
                }
            }
            return true;
        }

        // Persisted edits.json is untrusted input, even if normal API writes were
        // validated. Never restore malformed or ambiguous idempotency bindings.
        internal static bool ValidStoredBindingRecord(
            string? key, string? planHash,
            IEnumerable<(string? Id, string? ItemId)>? items)
        {
            if (string.IsNullOrWhiteSpace(key) || key.Length > 128 || key.Trim() != key
                || planHash == null || planHash.Length is < 16 or > 128
                || items == null)
                return false;
            var logicalIds = new HashSet<string>(StringComparer.Ordinal);
            var nativeIds = new HashSet<string>(StringComparer.Ordinal);
            int count = 0;
            foreach (var (id, itemId) in items)
            {
                if (++count > MaxBindings || id == null || itemId == null
                    || !nativeIds.Add(itemId))
                    return false;
                try { ValidateBinding(id, itemId, logicalIds); }
                catch (ArgumentException) { return false; }
            }
            return true;
        }

        // A checkpoint is only safe to use when every native item can be identified
        // uniquely. An empty list is valid for a genuinely empty timeline.
        internal static void ValidateSnapshotItemIds(IEnumerable<string> itemIds)
        {
            if (itemIds == null) throw new ArgumentException("checkpoint item ids are missing");
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var id in itemIds)
            {
                if (string.IsNullOrWhiteSpace(id) || id.Trim() != id ||
                    id.Any(char.IsControl) || !seen.Add(id))
                    throw new ArgumentException("checkpoint item ids are missing, malformed, or duplicated");
            }
        }

        // Rollback deletes items. Never apply a checkpoint to an unknown,
        // unsaved, or different project even when timeline IDs happen to match.
        internal static bool SameProject(string? expected, string? current)
        {
            if (string.IsNullOrWhiteSpace(expected) || string.IsNullOrWhiteSpace(current))
                return false;
            try
            {
                return string.Equals(Path.GetFullPath(expected), Path.GetFullPath(current),
                    StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException)
            {
                return false;
            }
        }

        internal static bool IsSameSaveTarget(string? beforePath, object? beforeTimeline,
            string? currentPath, object? currentTimeline)
            => ReferenceEquals(beforeTimeline, currentTimeline) &&
                (beforePath == null ? currentPath == null : SameProject(beforePath, currentPath));

        // Reopening a project can replace its timelines, even at the same path.
        // Old records without a live identity remain readable for backup restore.
        internal static string? ItemRollbackTimelineError(string? expected, string? current)
        {
            if (string.IsNullOrWhiteSpace(expected) || string.IsNullOrWhiteSpace(current))
                return "CHECKPOINT_TIMELINE_UNAVAILABLE";
            return string.Equals(expected, current, StringComparison.Ordinal) ? null : "CHECKPOINT_TIMELINE_MISMATCH";
        }

        internal static bool MatchesRollbackInventory(IReadOnlySet<string> expected, string[]? observed)
        {
            if (observed == null || observed.Length != expected.Count)
                return false;
            try { ValidateSnapshotItemIds(observed); }
            catch (ArgumentException) { return false; }
            return expected.SetEquals(observed);
        }

        // Checkpoint backups must belong to the same still-saved project at
        // both capture and publication time. A project switch or unsaved edit
        // during an asynchronous copy must invalidate the backup.
        internal static bool IsStableSavedProject(
            string? expected, string? current, bool? isSaved) =>
            isSaved is true && SameProject(expected, current);

        internal static bool IsStableSavedCheckpointSource(
            string? expectedProject, string? currentProject, bool? isSaved,
            string? expectedTimeline, string? currentTimeline) =>
            IsStableSavedProject(expectedProject, currentProject, isSaved) &&
            ItemRollbackTimelineError(expectedTimeline, currentTimeline) == null;

        // Checkpoint records are restored from JSON. Never allow a forged
        // BackupPath to delete files outside the private checkpoint directory.
        internal static bool IsOwnedBackupPath(string? path, string backupDirectory)
        {
            if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(backupDirectory))
                return false;
            try
            {
                string full = Path.GetFullPath(path);
                string parent = Path.GetDirectoryName(full) ?? "";
                string name = Path.GetFileName(full);
                return string.Equals(parent, Path.GetFullPath(backupDirectory),
                           StringComparison.OrdinalIgnoreCase) &&
                       name.StartsWith("cp_", StringComparison.Ordinal) &&
                       name.EndsWith(".ymmp", StringComparison.OrdinalIgnoreCase) &&
                       name.Length is >= 16 and <= 72 &&
                       name[3..^5].All(char.IsLetterOrDigit) &&
                       name[3..^5].All(ch => ch <= 127);
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException)
            {
                return false;
            }
        }

        // Do not prune the file currently opened by the editor. If the active
        // project cannot be identified, preserve the backup rather than risk
        // deleting a live project document.
        internal static bool CanPruneBackup(string? path, string backupDirectory, string? currentProject) =>
            !string.IsNullOrWhiteSpace(currentProject) &&
            IsOwnedBackupPath(path, backupDirectory) &&
            !SameProject(path, currentProject);

        // Bind a restorable backup to the bytes that were actually copied. An
        // external edit (even with preserved size and timestamps) invalidates it.
        internal static string ComputeBackupSha256(string path)
        {
            using var stream = File.OpenRead(path);
            if (stream.Length == 0)
                throw new InvalidDataException("Cannot create a checkpoint backup from an empty project.");
            return Convert.ToHexString(SHA256.HashData(stream));
        }

        internal static bool IsValidBackupSha256(string? hash) =>
            hash is { Length: 64 } && hash.All(ch =>
                (ch >= '0' && ch <= '9') ||
                (ch >= 'a' && ch <= 'f') ||
                (ch >= 'A' && ch <= 'F'));

        // Keep the verified project path stable until YMM4 finishes opening it.
        internal sealed class VerifiedBackup(string path) : IDisposable
        {
            private readonly List<SafeFileHandle> directories = new();
            private FileStream? stream;

            internal string BackupPath { get; } = path;
            internal long ByteLength { get; private set; }
            internal DateTime LastWriteUtc { get; private set; }

            internal bool LockDirectories()
            {
                var parents = new Stack<string>();
                for (string? directory = Path.GetDirectoryName(BackupPath);
                     directory != null && !Path.EndsInDirectorySeparator(directory);
                     directory = Path.GetDirectoryName(directory))
                    parents.Push(Path.GetFileName(directory));

                string root = Path.GetPathRoot(BackupPath)!;
                var handle = CreateFileW(root, FileListDirectory | FileReadAttributes,
                    FileShare.ReadWrite | FileShare.Delete, IntPtr.Zero, OpenExisting,
                    OpenReparsePoint | BackupSemantics, IntPtr.Zero);
                directories.Add(handle);
                if (!IsPlainDirectory(handle)) return false;

                // Resolve each component relative to the actual parent handle.
                // FileShare alone does not block changes to reparse attributes.
                foreach (string name in parents)
                {
                    handle = OpenChild(handle, name, FileListDirectory | FileReadAttributes,
                        FileShare.ReadWrite);
                    directories.Add(handle);
                    if (!IsPlainDirectory(handle)) return false;
                }
                return true;
            }

            private static bool IsPlainDirectory(SafeFileHandle handle) =>
                !handle.IsInvalid && (File.GetAttributes(handle) &
                    (FileAttributes.Directory | FileAttributes.ReparsePoint)) == FileAttributes.Directory;

            internal bool VerifyContents(string expectedSha256)
            {
                var handle = OpenChild(directories[^1], Path.GetFileName(BackupPath), GenericRead,
                    FileShare.Read);
                try
                {
                    if (handle.IsInvalid || (File.GetAttributes(handle) &
                        (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0)
                        return false;
                    // The retained child handles keep the directories nonempty.
                    // Recheck the same ancestors after acquiring the leaf, before
                    // passing its pathname to the host's path-only open API.
                    if (!directories.All(IsPlainDirectory)) return false;
                    stream = new FileStream(handle, FileAccess.Read);
                }
                finally
                {
                    if (stream == null)
                        handle.Dispose();
                }
                long length = stream.Length;
                if (length <= 0 || !string.Equals(Convert.ToHexString(SHA256.HashData(stream)),
                        expectedSha256, StringComparison.OrdinalIgnoreCase))
                    return false;
                ByteLength = length;
                LastWriteUtc = File.GetLastWriteTimeUtc(handle);
                return true;
            }

            public void Dispose()
            {
                stream?.Dispose();
                for (int i = directories.Count - 1; i >= 0; --i)
                    directories[i].Dispose();
            }
        }

        private const uint FileListDirectory = 0x00000001;
        private const uint FileReadAttributes = 0x00000080;
        private const uint GenericRead = 0x80000000;
        private const uint Synchronize = 0x00100000;
        private const uint OpenExisting = 3;
        private const uint OpenReparsePoint = 0x00200000;
        private const uint BackupSemantics = 0x02000000;
        private const uint CaseInsensitive = 0x00000040;
        private const uint FileSynchronousIoNonAlert = 0x00000020;

        [StructLayout(LayoutKind.Sequential)]
        private struct UnicodeString
        {
            internal ushort Length;
            internal ushort MaximumLength;
            internal IntPtr Buffer;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ObjectAttributes
        {
            internal int Length;
            internal IntPtr RootDirectory;
            internal IntPtr ObjectName;
            internal uint Attributes;
            internal IntPtr SecurityDescriptor;
            internal IntPtr SecurityQualityOfService;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct IoStatusBlock
        {
            internal IntPtr Status;
            internal UIntPtr Information;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern SafeFileHandle CreateFileW(string path, uint access, FileShare share,
            IntPtr security, uint creation, uint flags, IntPtr template);

        [DllImport("ntdll.dll", ExactSpelling = true)]
        private static extern int NtOpenFile(out SafeFileHandle handle, uint access,
            ref ObjectAttributes attributes, out IoStatusBlock ioStatus, FileShare share, uint options);

        private static SafeFileHandle OpenChild(SafeFileHandle parent, string name,
            uint access, FileShare share)
        {
            if (name.Length == 0 || name.Length > (ushort.MaxValue - 2) / 2)
                return new SafeFileHandle(IntPtr.Zero, ownsHandle: true);
            IntPtr buffer = Marshal.StringToHGlobalUni(name);
            IntPtr namePointer = IntPtr.Zero;
            try
            {
                var unicode = new UnicodeString
                {
                    Length = (ushort)(name.Length * 2),
                    MaximumLength = (ushort)((name.Length + 1) * 2),
                    Buffer = buffer
                };
                namePointer = Marshal.AllocHGlobal(Marshal.SizeOf<UnicodeString>());
                Marshal.StructureToPtr(unicode, namePointer, fDeleteOld: false);
                var attributes = new ObjectAttributes
                {
                    Length = Marshal.SizeOf<ObjectAttributes>(),
                    RootDirectory = parent.DangerousGetHandle(),
                    ObjectName = namePointer,
                    Attributes = CaseInsensitive
                };
                int status = NtOpenFile(out var handle, access | Synchronize, ref attributes, out _,
                    share, FileSynchronousIoNonAlert | OpenReparsePoint);
                GC.KeepAlive(parent);
                if (status >= 0) return handle;
                handle.Dispose();
                return new SafeFileHandle(IntPtr.Zero, ownsHandle: true);
            }
            finally
            {
                Marshal.FreeHGlobal(namePointer);
                Marshal.FreeHGlobal(buffer);
            }
        }

        // Only restore the checkpoint's own file for the currently open project.
        internal static VerifiedBackup? OpenVerifiedBackup(
            string? path, string backupDirectory, string? checkpointId,
            string? checkpointProject, string? currentProject, string? expectedSha256)
        {
            if (!OperatingSystem.IsWindows() || string.IsNullOrWhiteSpace(checkpointId) ||
                !IsValidBackupSha256(expectedSha256) ||
                !IsOwnedBackupPath(path, backupDirectory) ||
                !SameProject(checkpointProject, currentProject))
                return null;
            VerifiedBackup? backup = null;
            bool verified = false;
            try
            {
                string fullPath = Path.GetFullPath(path!);
                if (!string.Equals(Path.GetFileName(fullPath),
                        checkpointId + ".ymmp", StringComparison.OrdinalIgnoreCase))
                    return null;
                backup = new VerifiedBackup(fullPath);
                verified = backup.LockDirectories() && backup.VerifyContents(expectedSha256!);
                return verified ? backup : null;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or
                                       ArgumentException or NotSupportedException)
            {
                return null;
            }
            finally
            {
                if (!verified)
                    backup?.Dispose();
            }
        }

        internal enum BackupOpenResult
        {
            Unavailable,
            Unverified,
            Verified
        }

        internal static async Task<BackupOpenResult> VerifyBackupOpenAsync(
            Func<Task?> open, Func<bool> verifySavedProject)
        {
            try
            {
                var load = open();
                if (load == null)
                    return BackupOpenResult.Unavailable;
                await load;
                // A host may complete normally but report a rejected load.
                // The resulting project path alone cannot override that result.
                if (load is Task<bool> reported && !reported.Result)
                    return BackupOpenResult.Unverified;
                return verifySavedProject() ? BackupOpenResult.Verified : BackupOpenResult.Unverified;
            }
            catch (Exception)
            {
                // Invoking or awaiting the host can fail after it changes the
                // active project. Never report a verified restore or retry it.
                return BackupOpenResult.Unverified;
            }
        }

        // Check the source before and after making a staged copy. Only
        // publish verified bytes, without overwriting an existing checkpoint.
        internal static string CopyBackupVerified(string source, string destination)
        {
            string before = ComputeBackupSha256(source);
            string temp = destination + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.Copy(source, temp);
                string copied = ComputeBackupSha256(temp);
                string after = ComputeBackupSha256(source);
                if (!string.Equals(before, copied, StringComparison.Ordinal) ||
                    !string.Equals(after, copied, StringComparison.Ordinal))
                    throw new IOException("project file changed while copying checkpoint backup");
                File.Move(temp, destination);
                return copied;
            }
            finally
            {
                try { File.Delete(temp); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

    }
}
