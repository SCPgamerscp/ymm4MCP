using System.Diagnostics;
using System.Reflection;
using System.Text.Json;
using YMM4McpPlugin;

// Child mode exercises the production snapshot writer from a different OS
// process; a C# static lock cannot coordinate these processes.
if (args.Length == 3 && args[0] == "--snapshot-writer")
{
    int count = int.Parse(args[2]);
    for (int i = 0; i < count; i++)
        ReplaceSnapshot(args[1],
            "{\"writer\":" + Environment.ProcessId + ",\"sequence\":" + i + "}");
    return;
}

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

static void ReplaceSnapshot(string path, string content)
{
    var deadline = Stopwatch.StartNew();
    do
    {
        var version = JobSnapshotSafety.ReadSnapshot(path)?.Version;
        if (JobSnapshotSafety.TryWriteAtomic(path, content, version).WrittenVersion != null)
            return;
    }
    while (deadline.Elapsed < TimeSpan.FromSeconds(30));
    throw new IOException("The test writer did not obtain an unchanged job snapshot.");
}

string projectPath = Path.Combine(Path.GetTempPath(), "original.ymmp");
var originalExport = new ExportProjectIdentity(Guid.NewGuid(), Guid.NewGuid(), projectPath, true, Guid.NewGuid());
var restarted = originalExport with { SessionId = Guid.NewGuid(), TimelineId = Guid.NewGuid() };
var otherProject = originalExport with { ProjectPath = Path.Combine(Path.GetTempPath(), "other.ymmp") };
var untitled = originalExport with { ProjectPath = null, IsSaved = false };
Check(originalExport.Matches(originalExport with { IsSaved = false }),
    "Unsaved edits to the same live timeline remain exportable");
Check(!originalExport.Matches(otherProject) &&
    !originalExport.Matches(originalExport with { TimelineId = Guid.NewGuid() }),
    "A different project or a replaced timeline must not start the export");
Check(originalExport.Matches(restarted), "A restart may resume the same saved timeline and project path");
Check(!originalExport.Matches(restarted with { NativeTimelineId = Guid.NewGuid() }),
    "A different timeline within the same saved file must not resume");
Check(!originalExport.Matches(restarted with { ProjectPath = otherProject.ProjectPath }),
    "A different saved file must not resume even if it contains a copy of the timeline ID");
Check(!originalExport.Matches(restarted with { NativeTimelineId = null }) &&
    !(originalExport with { NativeTimelineId = null }).Matches(restarted) &&
    !(originalExport with { NativeTimelineId = Guid.Empty }).Matches(restarted with { NativeTimelineId = Guid.Empty }),
    "Missing or empty native timeline IDs must not authorize a restart");
Check((originalExport with { NativeTimelineId = null }).Matches(originalExport with { NativeTimelineId = null }),
    "The original active timeline remains available within a process without a native ID");
Check(!originalExport.Matches(restarted with { IsSaved = false }) &&
    !(originalExport with { IsSaved = false }).Matches(restarted),
    "A restart cannot recover unsaved edits on either side");
Check(untitled.Matches(untitled) && !untitled.Matches(untitled with { SessionId = restarted.SessionId }),
    "An untitled export requires the same live timeline");
Check(!originalExport.Matches(null) && !originalExport.Matches(originalExport with { TimelineId = Guid.Empty }),
    "Missing and invalid project identities cannot authorize an export");
var jobJson = new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };
var savedSource = ExportProjectIdentity.ReadSnapshot(
    JsonSerializer.SerializeToElement(originalExport, jobJson), jobJson);
Check(savedSource == originalExport && savedSource!.Matches(restarted),
    "Job snapshots must retain the identity needed after a process restart");
using (var malformed = JsonDocument.Parse("""{"sessionId":"not-a-guid"}"""))
{
    Check(ExportProjectIdentity.ReadSnapshot(malformed.RootElement, jobJson) == null,
        "Corrupt identity must not prevent reading the rest of a job snapshot");
}
Check(ExportProjectIdentity.ReadSnapshot(null, jobJson) == null,
    "Legacy snapshot evidence is unavailable without preventing read-only inspection");

foreach (var status in new[] { "queued", "running", "completed", "failed", "cancelled", "interrupted" })
    Check(JobSnapshotSafety.IsRestorable("job_12345678", "export", status, "valid-key"),
        "Valid persisted export job was rejected: " + status);
Check(!JobSnapshotSafety.IsRestorable(null, "export", "completed", null),
    "Null job IDs must be rejected");
Check(!JobSnapshotSafety.IsRestorable("../jobs.json", "export", "completed", null),
    "Malformed IDs must be rejected");
Check(!JobSnapshotSafety.IsRestorable("job_12345678", "unknown", "completed", null),
    "Unknown job kinds must be rejected");
Check(!JobSnapshotSafety.IsRestorable("job_12345678", "export", "unknown", null),
    "Unknown statuses must be rejected");
Check(!JobSnapshotSafety.IsRestorable("job_12345678", "export", "completed", "bad\nkey"),
    "Malformed idempotency keys must be rejected");

var directory = Path.Combine(Path.GetTempPath(), "ymm4-job-snapshot-test-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(directory);
try
{
    McpHttpServer.CheckAcceptance(Path.Combine(directory, "acceptance"), originalExport, Check);
    McpHttpServer.CheckRestoreWithMalformedRows(Path.Combine(directory, "corrupt-rows"), originalExport, Check);
    McpHttpServer.CheckResumeHistory(Path.Combine(directory, "resume-history"), originalExport, Check);
    McpHttpServer.CheckLegacyResumeHistory(Path.Combine(directory, "legacy-resume"), originalExport, Check);
    McpHttpServer.CheckSnapshotRetention(Path.Combine(directory, "retention"), originalExport, Check);
    await McpHttpServer.CheckCancellation(Path.Combine(directory, "cancellation"), originalExport, Check);
    McpHttpServer.CheckShutdownWithoutActiveJobs(Path.Combine(directory, "inactive-shutdown"), originalExport, Check);
    McpHttpServer.CheckConcurrentRegistryWrites(Path.Combine(directory, "concurrent-registry"), originalExport, Check);
    McpHttpServer.CheckCorruptSnapshot(Path.Combine(directory, "corrupt-snapshot"), originalExport, Check);
    McpHttpServer.CheckStoppedListenerRejectsDelayedWrites(Path.Combine(directory, "stopped-listener"), originalExport, Check);
    McpHttpServer.CheckShutdownRetriesPendingJobState(Path.Combine(directory, "pending-shutdown"), originalExport, Check);
    McpHttpServer.CheckCancellationPersistence(Path.Combine(directory, "cancel-persistence"), originalExport, Check);
    var path = Path.Combine(directory, "jobs.json");
    ReplaceSnapshot(path, "{\"version\":1}");
    ReplaceSnapshot(path, "{\"version\":2}");
    Check(JsonDocument.Parse(File.ReadAllText(path)).RootElement.GetProperty("version").GetInt32() == 2,
        "New snapshots must atomically replace old snapshots");
    // Repeated parallel replacements used to throw UnauthorizedAccessException
    // on Windows even though each writer had a unique staging filename.
    for (int round = 0; round < 4; round++)
    {
        Parallel.For(0, 32, i => ReplaceSnapshot(
            path, "{\"version\":" + (round * 32 + i) + "}"));
    }
    var version = JsonDocument.Parse(File.ReadAllText(path)).RootElement.GetProperty("version").GetInt32();
    Check(version >= 96 && version < 128, "Concurrent snapshot writes must never create mixed JSON");
    Check(!Directory.EnumerateFiles(directory, "*.tmp").Any(),
        "Successful snapshots must not leave temporary files");

    // Multiple YMM4 processes can share the same per-user snapshot directory.
    // Where available, give each writer its own OS session as well.
    var children = new List<Process>();
    bool separateSessions = OperatingSystem.IsLinux() && File.Exists("/usr/bin/setsid");
    try
    {
        for (int worker = 0; worker < 8; worker++)
        {
            var start = new ProcessStartInfo(separateSessions ? "/usr/bin/setsid" : "dotnet")
            {
                UseShellExecute = false,
                RedirectStandardError = true
            };
            if (separateSessions)
                start.ArgumentList.Add("dotnet");
            start.ArgumentList.Add(Assembly.GetExecutingAssembly().Location);
            start.ArgumentList.Add("--snapshot-writer");
            start.ArgumentList.Add(path);
            start.ArgumentList.Add("24");
            children.Add(Process.Start(start) ??
                throw new Exception("Could not launch cross-process snapshot writer"));
        }
        foreach (var child in children)
        {
            if (!child.WaitForExit(90000))
                throw new Exception("Cross-process snapshot writer timed out");
            Check(child.ExitCode == 0,
                "Cross-process snapshot writer failed: " + child.StandardError.ReadToEnd());
        }
        using var snapshot = JsonDocument.Parse(File.ReadAllText(path));
        Check(snapshot.RootElement.TryGetProperty("writer", out _) &&
              snapshot.RootElement.TryGetProperty("sequence", out _),
            "Cross-process writes must leave a complete JSON snapshot");
        Check(!Directory.EnumerateFiles(directory, "*.tmp").Any(),
            "Cross-process snapshot writers must not leak staging files");
    }
    finally
    {
        foreach (var child in children)
        {
            if (!child.HasExited)
                child.Kill(entireProcessTree: true);
            child.Dispose();
        }
    }

    var destinationDirectory = Path.Combine(directory, "occupied");
    Directory.CreateDirectory(destinationDirectory);
    bool failed = false;
    try { JobSnapshotSafety.TryWriteAtomic(destinationDirectory, "test", expectedVersion: null); }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
    {
        // Windows may report a directory destination as access denied.
        failed = true;
    }
    Check(failed, "Replacing a directory must fail");
    Check(!Directory.EnumerateFiles(directory, "*.tmp").Any(),
        "Failed snapshots must clean up temporary files");
}
finally
{
    Directory.Delete(directory, recursive: true);
}
Console.WriteLine("Job snapshot safety regression tests passed");
