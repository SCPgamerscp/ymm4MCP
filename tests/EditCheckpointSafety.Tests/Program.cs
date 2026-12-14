using System.Security.Cryptography;
using YMM4McpPlugin;

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

Check(!ExportInvocationPolicy.AcceptsObservableProjectOpen(typeof(ObservableBackupOpen).GetMethod(nameof(ObservableBackupOpen.OpenWithoutCompletion))!),
    "A void path-taking overload must not start a verified restore");
var openPath = typeof(ObservableBackupOpen).GetMethod(nameof(ObservableBackupOpen.OpenAsync), [typeof(string)])!;
Check(ExportInvocationPolicy.AcceptsObservableProjectOpen(openPath),
    "A path-taking ValueTask overload can report when the restore finishes");
var openDialog = typeof(ObservableBackupOpen).GetMethod(nameof(ObservableBackupOpen.OpenAsync), Type.EmptyTypes)!;
Check(!ExportInvocationPolicy.AcceptsObservableProjectOpen(openDialog),
    "An awaitable overload without a project path must not start a restore");
var observableOpen = new ObservableBackupOpen();
var openTask = ExportInvocationPolicy.InvokeProjectPathMethod(openPath, observableOpen, "backup.ymmp");
Check(openTask is { IsCompleted: false } && observableOpen.Path == "backup.ymmp",
    "Restore should hold its backup handle while the returned load is pending");
observableOpen.Loaded.SetResult();
Check(openTask is { IsCompletedSuccessfully: true }, "Completion must come from the selected load");

Check(await EditCheckpointSafety.VerifyBackupOpenAsync(() => null, () => true)
        == EditCheckpointSafety.BackupOpenResult.Unavailable,
    "An unsupported load method must remain distinguishable from a possible project change");
int verifiedLoads = 0;
bool VerifyOpenedProject()
{
    verifiedLoads++;
    return true;
}
var falseResultMethod = typeof(ObservableBackupOpen).GetMethod(nameof(ObservableBackupOpen.RejectAsync))!;
Check(ExportInvocationPolicy.AcceptsObservableProjectOpen(falseResultMethod),
    "The reflected load must retain the typed ValueTask result");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(
        () => ExportInvocationPolicy.InvokeProjectPathMethod(falseResultMethod, observableOpen, "backup.ymmp"),
        VerifyOpenedProject) == EditCheckpointSafety.BackupOpenResult.Unverified,
    "An explicitly rejected load cannot be confirmed from a matching project path");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(
        () => Task.FromException(new IOException()), VerifyOpenedProject)
        == EditCheckpointSafety.BackupOpenResult.Unverified,
    "A project load that faults after invocation must report an unknown outcome");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(
        () => Task.FromCanceled(new CancellationToken(true)), VerifyOpenedProject)
        == EditCheckpointSafety.BackupOpenResult.Unverified,
    "Cancellation cannot prove that the host left the original project unchanged");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(
        () => throw new InvalidOperationException(), VerifyOpenedProject)
        == EditCheckpointSafety.BackupOpenResult.Unverified,
    "A synchronous host exception must report an unknown outcome");
Check(verifiedLoads == 0, "Rejected loads must not attempt to certify the live project");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(() => Task.FromResult(true), VerifyOpenedProject)
        == EditCheckpointSafety.BackupOpenResult.Verified && verifiedLoads == 1,
    "An affirmative load still requires readback of the saved project");
Check(await EditCheckpointSafety.VerifyBackupOpenAsync(() => Task.CompletedTask, () => false)
        == EditCheckpointSafety.BackupOpenResult.Unverified,
    "A void asynchronous load must not bypass the saved-project check");

var seen = new HashSet<string>(StringComparer.Ordinal);
EditCheckpointSafety.ValidateBinding("scene-1", "native:item-1", seen);
Check(seen.Count == 1, "valid binding rejected");

void ExpectInvalid(string logicalId, string itemId)
{
    try
    {
        EditCheckpointSafety.ValidateBinding(logicalId, itemId, seen);
        throw new Exception("invalid binding accepted");
    }
    catch (ArgumentException) { }
}

ExpectInvalid("scene-1", "native:other"); // duplicate logical ID
ExpectInvalid(" ", "native:other");
ExpectInvalid(" scene-2", "native:other");
ExpectInvalid("scene\n3", "native:other");
ExpectInvalid("scene-4", "native:\0bad");
ExpectInvalid(new string('x', 513), "native:other");
var rollbackItems = new[] { "first", "second" };
using (var validRevisions = System.Text.Json.JsonDocument.Parse("""{"second":"r2","first":"r1"}"""))
{
    var revisions = EditCheckpointSafety.ParseRollbackRevisions(validRevisions.RootElement, rollbackItems);
    Check(revisions["first"] == "r1" && revisions["second"] == "r2",
        "Rollback must take the expected revision for each target independently of order");
}
foreach (var invalid in new[]
{
    """null""",
    """{"first":"r1"}""",
    """{"first":"r1","unrelated":"r2"}""",
    """{"first":"r1","second":" "}""",
    """{"first":"r1","first":"r2","second":"r3"}"""
})
{
    using var invalidRevisions = System.Text.Json.JsonDocument.Parse(invalid);
    try
    {
        EditCheckpointSafety.ParseRollbackRevisions(invalidRevisions.RootElement, rollbackItems);
        throw new Exception("An incomplete or ambiguous rollback revision map was accepted");
    }
    catch (ArgumentException) { }
}

Check(EditCheckpointSafety.MaxBindings == 5000, "binding limit changed unexpectedly");

// A corrupt or legacy edits.json must not bypass validation during restart.
var stored = new (string? Id, string? ItemId)[]
{
    ("scene-a", "native:a"), ("scene-b", "native:b")
};
var storedHash = new string('a', 64);
Check(EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash, stored),
    "valid persisted EditPlan bindings rejected");
Check(EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash,
        Array.Empty<(string? Id, string? ItemId)>()),
    "empty persisted bindings must remain valid");
Check(!EditCheckpointSafety.ValidStoredBindingRecord(null, storedHash, stored),
    "missing idempotency key accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", "short", stored),
    "malformed persisted plan hash accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash, null),
    "missing persisted item list accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash,
        new (string? Id, string? ItemId)[] { ("same", "native:a"), ("same", "native:b") }),
    "duplicate logical IDs in persisted bindings accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash,
        new (string? Id, string? ItemId)[] { ("a", "native:a"), ("b", "native:a") }),
    "duplicate native IDs in persisted bindings accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash,
        new (string? Id, string? ItemId)[] { ("a", null) }),
    "null persisted native ID accepted");
Check(!EditCheckpointSafety.ValidStoredBindingRecord("plan-1", storedHash,
        Enumerable.Range(0, EditCheckpointSafety.MaxBindings + 1)
            .Select(i => ((string?)$"scene-{i}", (string?)$"native:{i}"))),
    "oversized persisted binding list accepted");

// A first binding save is subject to the same live timeline checks as a retry.
// No previous record must not mean arbitrary or nonexistent item IDs are accepted.
var initial = Array.Empty<(string Id, string ItemId, string? Revision)>();
var initialValid = new[] { (Id: "scene-a", ItemId: "native:a", Revision: (string?)"rev-a") };
var liveA = new[] { ("native:a", "rev-a") };
var liveB = new[] { ("native:b", "rev-b") };
var liveAB = liveA.Concat(liveB).ToArray();
Check(EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid,
        liveA), "first binding save for a live item rejected");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid,
        new[] { ("native:other", "rev-a") }), "first save accepted a nonexistent native item");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid,
        new[] { ("native:a", "rev-a"), ("", "rev-x") }), "first save accepted a timeline with an unidentified item");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid,
        liveA.Concat(liveA).ToArray()), "first save accepted duplicate live identities");

var editedLiveA = new[] { ("native:a", "rev-edited") };
Check(!EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid, editedLiveA),
    "first save must reject a revision changed after the caller's readback");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(initial, initialValid, new[] { ("native:a", "") }),
    "a missing live revision cannot verify the claimed revision");
Check(EditCheckpointSafety.CompatibleBindingUpdate(initial,
        new (string Id, string ItemId, string? Revision)[] { ("scene-a", "native:a", null) }, liveA),
    "a legacy binding without a revision must remain usable by ID");

// Reconcile must extend partial plans without allowing live native bindings to
// be silently remapped or revised. A deleted native item may be replaced.
var original = new (string Id, string ItemId, string? Revision)[]
{
    ("scene-a", "native:a", "rev-a")
};
var expanded = new (string Id, string ItemId, string? Revision)[]
{
    ("scene-a", "native:a", "rev-a"),
    ("scene-b", "native:b", "rev-b")
};
Check(EditCheckpointSafety.CompatibleBindingUpdate(original, expanded,
        liveAB),
    "partial EditPlan binding extension must be allowed");
Check(EditCheckpointSafety.CompatibleBindingUpdate(expanded,
        new[] { expanded[1], expanded[0] }, liveAB),
    "reordering identical bindings must not cause a conflict");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:b", "rev-b") }, liveAB),
    "a surviving native item must not be remapped");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:a", "changed") }, liveA),
    "a surviving native item revision must not be changed");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original, original, editedLiveA),
    "an unchanged binding receipt must be rejected when its live revision changed");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:b", "rev-stale") }, liveB),
    "a replacement after deletion must carry the replacement's current revision");
Check(EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:b", "rev-b") }, liveB),
    "a deleted native item may be replaced during reconcile");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:missing", "rev-b") }, liveB),
    "replacement bindings must point to live native items");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original, expanded,
        liveAB.Concat(liveA).ToArray()),
    "ambiguous live item IDs must fail closed");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original, expanded, null),
    "missing timeline snapshot must not authorize remaps");
Check(!EditCheckpointSafety.CompatibleBindingUpdate(original,
        new[] { ("scene-a", "native:a", "rev-a"), ("scene-b", "native:a", "rev-b") },
        liveA),
    "two logical bindings must not claim the same native item");

// A missing or ambiguous snapshot must never authorize destructive rollback.
EditCheckpointSafety.ValidateSnapshotItemIds(Array.Empty<string>());
EditCheckpointSafety.ValidateSnapshotItemIds(new[] { "item-1", "item-2" });
foreach (var invalid in new[]
{
    new[] { "item-1", "item-1" },
    new[] { "item-1", "" },
    new[] { "item-1", " item-2" },
    new[] { "item-1", "item\n2" },
})
{
    try
    {
        EditCheckpointSafety.ValidateSnapshotItemIds(invalid);
        throw new Exception("ambiguous checkpoint snapshot accepted");
    }
    catch (ArgumentException) { }
}
Check(!EditCheckpointSafety.SameProject(null, "C:\\project.ymmp"),
    "unknown checkpoint project must fail closed");
Check(!EditCheckpointSafety.SameProject("C:\\one.ymmp", null),
    "unknown current project must fail closed");
Check(!EditCheckpointSafety.SameProject("C:\\one.ymmp", "C:\\two.ymmp"),
    "different projects must not share checkpoints");
Check(EditCheckpointSafety.SameProject("C:\\one.ymmp", "C:\\ONE.ymmp"),
    "Windows project path comparison should be case-insensitive");
var saveTimeline = new object();
Check(EditCheckpointSafety.IsSameSaveTarget("C:\\one.ymmp", saveTimeline, "C:\\ONE.ymmp", saveTimeline),
    "the same saved path and active timeline must remain writable");
Check(!EditCheckpointSafety.IsSameSaveTarget("C:\\one.ymmp", saveTimeline, "C:\\two.ymmp", saveTimeline) &&
      !EditCheckpointSafety.IsSameSaveTarget("C:\\one.ymmp", saveTimeline, "C:\\one.ymmp", new object()),
    "a changed path or replaced timeline must block a save after backup");
Check(EditCheckpointSafety.IsSameSaveTarget(null, saveTimeline, null, saveTimeline) &&
      !EditCheckpointSafety.IsSameSaveTarget(null, saveTimeline, null, new object()),
    "an unchanged untitled project can save, but another untitled project cannot consume that request");

string checkpointTimeline = "timeline:" + Guid.NewGuid().ToString("N");
string otherTimeline = "timeline:" + Guid.NewGuid().ToString("N");
Check(EditCheckpointSafety.ItemRollbackTimelineError(checkpointTimeline, checkpointTimeline) == null,
    "the checkpoint's live timeline must allow item rollback");
Check(EditCheckpointSafety.ItemRollbackTimelineError(checkpointTimeline, otherTimeline) == "CHECKPOINT_TIMELINE_MISMATCH",
    "a different or reopened timeline in the same project must block item rollback");
Check(EditCheckpointSafety.ItemRollbackTimelineError(null, checkpointTimeline) == "CHECKPOINT_TIMELINE_UNAVAILABLE" &&
      EditCheckpointSafety.ItemRollbackTimelineError(checkpointTimeline, null) == "CHECKPOINT_TIMELINE_UNAVAILABLE",
    "legacy checkpoints or unavailable live timelines must not authorize item deletion");

var rollbackSurvivors = new HashSet<string>(StringComparer.Ordinal) { "kept-a", "kept-b" };
Check(EditCheckpointSafety.MatchesRollbackInventory(rollbackSurvivors, ["kept-b", "kept-a"]),
    "A complete rollback readback can return the retained items in a different order");
Check(!EditCheckpointSafety.MatchesRollbackInventory(rollbackSurvivors, ["kept-a", "kept-b", "added"]),
    "A no-op or partial deletion must not report a complete rollback");
Check(!EditCheckpointSafety.MatchesRollbackInventory(rollbackSurvivors, ["kept-a", "added"]),
    "A matching count must not conceal collateral deletion and a remaining target");
Check(!EditCheckpointSafety.MatchesRollbackInventory(rollbackSurvivors, ["kept-a", "kept-a"]),
    "A duplicate live ID must not replace a retained item");
Check(!EditCheckpointSafety.MatchesRollbackInventory(rollbackSurvivors, null),
    "An unreadable inventory cannot confirm a rollback");
Check(EditCheckpointSafety.MatchesRollbackInventory(new HashSet<string>(), []),
    "An observed empty timeline can confirm deletion of every item added to an empty checkpoint");

// A checkpoint backup is only valid while the same project remains saved.
// A project switch or an edit during the copy must invalidate the backup.
Check(EditCheckpointSafety.IsStableSavedProject("C:\\video\\one.ymmp",
        "C:\\VIDEO\\ONE.ymmp", true), "stable saved project rejected");
Check(!EditCheckpointSafety.IsStableSavedProject("C:\\video\\one.ymmp",
        "C:\\video\\two.ymmp", true), "project switch accepted during backup");
Check(!EditCheckpointSafety.IsStableSavedProject("C:\\video\\one.ymmp",
        "C:\\video\\one.ymmp", false), "unsaved edit accepted during backup");
Check(!EditCheckpointSafety.IsStableSavedProject("C:\\video\\one.ymmp",
        "C:\\video\\one.ymmp", null), "unknown save state accepted during backup");
Check(!EditCheckpointSafety.IsStableSavedProject("C:\\video\\one.ymmp",
        null, true), "unknown project accepted during backup");
Check(EditCheckpointSafety.IsStableSavedCheckpointSource("C:\\video\\one.ymmp",
        "C:\\VIDEO\\ONE.ymmp", true, checkpointTimeline, checkpointTimeline),
    "the saved project and original timeline must allow a checkpoint backup");
Check(!EditCheckpointSafety.IsStableSavedCheckpointSource("C:\\video\\one.ymmp",
        "C:\\video\\one.ymmp", true, checkpointTimeline, otherTimeline),
    "reopening the same project during backup must invalidate the snapshot");
Check(!EditCheckpointSafety.IsStableSavedCheckpointSource("C:\\video\\one.ymmp",
        "C:\\video\\one.ymmp", true, checkpointTimeline, null),
    "an unknown live timeline must not allow a checkpoint backup");

string ownedDir = Path.Combine(Path.GetTempPath(), "ymm4-owned-backups");
Check(EditCheckpointSafety.IsOwnedBackupPath(Path.Combine(ownedDir, "cp_12345678.ymmp"), ownedDir),
    "owned checkpoint backup rejected");
Check(!EditCheckpointSafety.IsOwnedBackupPath(Path.Combine(ownedDir, "..", "outside", "cp_12345678.ymmp"), ownedDir),
    "backup cleanup escaped its directory");
Check(!EditCheckpointSafety.IsOwnedBackupPath(Path.Combine(ownedDir, "other.ymmp"), ownedDir),
    "non-checkpoint backup accepted for deletion");
Check(!EditCheckpointSafety.IsOwnedBackupPath(Path.Combine(ownedDir, "cp_12345678.txt"), ownedDir),
    "non-ymmp file accepted for deletion");
Check(!EditCheckpointSafety.IsOwnedBackupPath(null, ownedDir),
    "null backup path accepted for deletion");

// Never delete a checkpoint backup that is currently open as a project.
string pruningDir = Path.Combine(Path.GetTempPath(), "ymm4-prune-" + Guid.NewGuid().ToString("N"));
string activeBackup = Path.Combine(pruningDir, "cp_12345678.ymmp");
Check(!EditCheckpointSafety.CanPruneBackup(activeBackup, pruningDir, activeBackup),
    "active restored project must not be pruned");
Check(!EditCheckpointSafety.CanPruneBackup(activeBackup, pruningDir, null),
    "unknown current project must not authorize backup deletion");
Check(EditCheckpointSafety.CanPruneBackup(activeBackup, pruningDir, "C:\\other\\project.ymmp"),
    "inactive owned backup should be prunable");
Check(!EditCheckpointSafety.CanPruneBackup(Path.Combine(pruningDir, "..", "outside", "cp_12345678.ymmp"),
        pruningDir, "C:\\other\\project.ymmp"),
    "backup pruning must reject escaped paths");

// Full rollback requires an owned backup with the exact SHA-256 recorded at
// checkpoint creation. Replacing the bytes while preserving size/timestamps
// must never result in a successful restore.
if (OperatingSystem.IsWindows())
{
    string restoreDir = Path.Combine(Path.GetTempPath(), "ymm4-restore-" + Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(restoreDir);
    try
    {
        const string checkpointId = "cp_12345678";
        const string project = "C:\\video\\project.ymmp";
        string backup = Path.Combine(restoreDir, checkpointId + ".ymmp");
        File.WriteAllText(backup, "original backup payload");
        File.SetLastWriteTimeUtc(backup, new DateTime(2026, 12, 5, 5, 0, 0, DateTimeKind.Utc));
        var verifiedTimestamp = File.GetLastWriteTimeUtc(backup);
        string hash = EditCheckpointSafety.ComputeBackupSha256(backup);
        bool IsRestorable(string path, string id, string? source, string active, string? digest)
        {
            using var verified = EditCheckpointSafety.OpenVerifiedBackup(path, restoreDir, id, source, active, digest);
            return verified != null;
        }
        Check(EditCheckpointSafety.IsValidBackupSha256(hash), "generated SHA-256 is invalid");
        Check(!EditCheckpointSafety.IsValidBackupSha256(null), "missing digest accepted");
        Check(!EditCheckpointSafety.IsValidBackupSha256(new string('a', 63)), "short digest accepted");
        Check(!EditCheckpointSafety.IsValidBackupSha256(new string('g', 64)), "nonhex digest accepted");
        using (var verified = EditCheckpointSafety.OpenVerifiedBackup(
                   backup, restoreDir, checkpointId, project, project, hash))
        {
            Check(verified?.BackupPath == backup, "the verified path must be the owned backup");
            Check(verified?.ByteLength == new FileInfo(backup).Length,
                "the restore receipt must use the byte count of the verified file");
            Check(verified is not null && verified.LastWriteUtc == verifiedTimestamp &&
                verified.LastWriteUtc.Kind == DateTimeKind.Utc,
                "the restore receipt must use the verified file's UTC write time");
            Check(File.ReadAllText(backup) == "original backup payload",
                "the host must be able to open a second read handle");
            bool writeBlocked = false;
            try { using var writer = File.Open(backup, FileMode.Open, FileAccess.Write, FileShare.Read); }
            catch (IOException) { writeBlocked = true; }
            Check(writeBlocked, "an external writer must be refused until the verified handle is disposed");
            bool renameBlocked = false;
            try { File.Move(backup, backup + ".moved"); }
            catch (IOException) { renameBlocked = true; }
            Check(renameBlocked, "a verified backup must not be renamed during restore");
            bool directoryRenameBlocked = false;
            try { Directory.Move(restoreDir, restoreDir + ".moved"); }
            catch (IOException) { directoryRenameBlocked = true; }
            if (!directoryRenameBlocked)
                Directory.Move(restoreDir + ".moved", restoreDir);
            Check(directoryRenameBlocked, "the backup directory must stay in place during restore");
        }
        Check(!IsRestorable(backup, checkpointId, project, project, null),
            "legacy backup without integrity digest must fail closed");
        Check(!IsRestorable(backup, "cp_87654321", project, project, hash),
            "a checkpoint must not restore another checkpoint's backup");
        Check(!IsRestorable(backup, checkpointId, project,
                "C:\\video\\different.ymmp", hash), "backup must not restore into a different project");
        Check(!IsRestorable(backup, checkpointId, null, project, hash),
            "unknown source project must reject restore");
        Check(!IsRestorable(
                Path.Combine(restoreDir, "..", "outside", checkpointId + ".ymmp"),
                checkpointId, project, project, hash),
            "restore must reject paths outside the private backup directory");
        var originalTimestamp = File.GetLastWriteTimeUtc(backup);
        File.WriteAllText(backup, "modified backup payload");
        File.SetLastWriteTimeUtc(backup, originalTimestamp);
        Check(!IsRestorable(backup, checkpointId, project, project, hash),
            "modified backup with identical length and timestamp must fail");
        File.WriteAllText(backup, "");
        string emptyHash = Convert.ToHexString(SHA256.HashData(Array.Empty<byte>()));
        Check(!IsRestorable(backup, checkpointId, project, project, emptyHash),
            "legacy empty backups must not be opened even when their expected digest matches");
        File.Delete(backup);
        Check(!IsRestorable(backup, checkpointId, project, project, hash),
            "missing backups must not be opened");

        string copy = Path.Combine(restoreDir, "ordinary.ymmp");
        File.WriteAllText(copy, "original backup payload");
        File.CreateSymbolicLink(backup, copy);
        Check(!IsRestorable(backup, checkpointId, project, project, hash),
            "a link to a file with the expected digest must not be opened");
        File.Delete(backup);

        string target = Path.Combine(restoreDir, "target");
        string nested = Path.Combine(target, "nested");
        Directory.CreateDirectory(nested);
        string nestedBackup = Path.Combine(nested, checkpointId + ".ymmp");
        File.Copy(copy, nestedBackup);
        using (var direct = EditCheckpointSafety.OpenVerifiedBackup(
                   nestedBackup, nested, checkpointId, project, project, hash))
            Check(direct != null, "a normal nested backup path should open");
        string linkedDirectory = Path.Combine(restoreDir, "linked");
        Directory.CreateSymbolicLink(linkedDirectory, target);
        string linkedNested = Path.Combine(linkedDirectory, "nested");
        using var linked = EditCheckpointSafety.OpenVerifiedBackup(
            Path.Combine(linkedNested, checkpointId + ".ymmp"),
            linkedNested, checkpointId, project, project, hash);
        Check(linked == null, "a backup reached through a linked ancestor must not be opened");
    }
    finally
    {
        Directory.Delete(restoreDir, recursive: true);
    }
}

string root = Path.Combine(Path.GetTempPath(), "ymm4-checkpoint-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
try
{
    string source = Path.Combine(root, "source.ymmp");
    string destination = Path.Combine(root, "cp.ymmp");
    File.WriteAllBytes(source, new byte[] { 1, 2, 3, 4, 5 });
    string copiedHash = EditCheckpointSafety.CopyBackupVerified(source, destination);
    Check(File.ReadAllBytes(destination).SequenceEqual(File.ReadAllBytes(source)),
        "published checkpoint bytes differ from source");
    Check(string.Equals(copiedHash, EditCheckpointSafety.ComputeBackupSha256(source), StringComparison.Ordinal),
        "verified copy did not return the actual source digest");
    Check(!Directory.EnumerateFiles(root, "*.tmp").Any(), "temporary file leaked after success");

    byte[] checkpoint = File.ReadAllBytes(destination);
    File.WriteAllBytes(source, new byte[] { 6, 7, 8, 9, 10 });
    try
    {
        EditCheckpointSafety.CopyBackupVerified(source, destination);
        throw new Exception("copying to an existing checkpoint unexpectedly succeeded");
    }
    catch (IOException) { }
    Check(File.Exists(destination) && File.ReadAllBytes(destination).SequenceEqual(checkpoint),
        "a destination collision must preserve the existing checkpoint bytes");
    Check(!Directory.EnumerateFiles(root, "*.tmp").Any(), "temporary file leaked after destination collision");

    string failed = Path.Combine(root, "missing-backup.ymmp");
    try
    {
        EditCheckpointSafety.CopyBackupVerified(Path.Combine(root, "not-found.ymmp"), failed);
        throw new Exception("copying a missing project unexpectedly succeeded");
    }
    catch (FileNotFoundException) { }
    Check(!File.Exists(failed), "failed copy published a backup file");
    Check(!Directory.EnumerateFiles(root, "*.tmp").Any(), "temporary file leaked after failure");

    File.WriteAllBytes(source, Array.Empty<byte>());
    string empty = Path.Combine(root, "empty-backup.ymmp");
    bool emptyRejected = false;
    try { EditCheckpointSafety.CopyBackupVerified(source, empty); }
    catch (InvalidDataException) { emptyRejected = true; }
    Check(emptyRejected, "an empty saved project must not be published as a restorable checkpoint");
    Check(!File.Exists(empty), "an empty project left a published backup");
    Check(!Directory.EnumerateFiles(root, "*.tmp").Any(), "temporary file leaked after rejecting an empty project");
}
finally
{
    Directory.Delete(root, recursive: true);
}
Console.WriteLine("Edit checkpoint safety tests passed");

class ObservableBackupOpen
{
    public TaskCompletionSource Loaded { get; } = new();
    public string? Path { get; private set; }

    public ValueTask OpenAsync(string path)
    {
        Path = path;
        return new ValueTask(Loaded.Task);
    }

    public Task OpenAsync() => Task.CompletedTask;
    public ValueTask<bool> RejectAsync(string path) => ValueTask.FromResult(false);
    public void OpenWithoutCompletion(string path) { }
}
