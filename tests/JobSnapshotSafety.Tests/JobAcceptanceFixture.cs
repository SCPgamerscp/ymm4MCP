using System.Net;
using System.Text.Json;

namespace YMM4McpPlugin
{
    // Compile the production job registry without loading the YMM4 UI.
    public partial class McpHttpServer
    {
        private readonly SemaphoreSlim _editGate = new(1);
        private HttpListener? _listener;

        private static object Failure(string code, string message) => new { code, message };
        private void Log(string message) { }
        private Task<object> EnqueueExport(HttpListenerRequest request, HttpListener listener) => throw new NotSupportedException();
        private object RestartExport(McpJob job, HttpListener listener) => throw new NotSupportedException();
        private static bool SameJobRequest(McpJob job, string kind, Dictionary<string, object?> request,
            ExportProjectIdentity source) => job.Kind == kind && job.ExportSource == source
                && job.Request["output_path"]?.ToString() == request["output_path"]?.ToString();

        private McpJob? CreateJob(string kind, Dictionary<string, object?> request, string? key,
            ExportProjectIdentity source, out bool created, out string? errorCode, McpJob? resumedFrom = null)
            => CreateJob(kind, request, key, source, out created, out errorCode, _listener, resumedFrom);

        private object CancelJob(string id) => CancelJob(id, _listener);

        internal static void CheckAcceptance(string directory, ExportProjectIdentity source, Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };

            // A directory with the destination name rejects the atomic file replacement.
            Directory.CreateDirectory(JobsFilePath);
            var rejected = registry.CreateJob("export", request, "export-test", source,
                out bool created, out string? errorCode);
            check(rejected == null && !created && errorCode == "JOB_PERSIST_FAILED" &&
                registry.FindIdempotentJob("export-test") == null,
                "a job whose first snapshot failed must not be registered or acknowledged");
            Directory.Delete(JobsFilePath);

            // Start no worker. The accepted job must already survive an immediate restart.
            var accepted = registry.CreateJob("export", request, "export-test", source, out created, out errorCode);
            check(accepted != null && created && errorCode == null, "the same key must remain retryable after a failed write");
            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            var pending = restored.FindIdempotentJob("export-test");
            check(pending != null && pending.Id == accepted!.Id && pending.Status == "interrupted",
                "the accepted job ID must be recoverable before the export worker runs");

            var retried = registry.CreateJob("export", request, "export-test", source, out created, out errorCode);
            check(ReferenceEquals(retried, accepted) && !created && errorCode == null,
                "retrying an accepted request must return the original job");
        }

        internal static void CheckRestoreWithMalformedRows(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var pending = registry.CreateJob("export", request, "pending", source, out _, out _)!;
            var finished = registry.CreateJob("export", request, "finished", source, out _, out _)!;
            registry.UpdateJob(finished, "completed", phase: "verify", progress: 100);

            using var original = JsonDocument.Parse(File.ReadAllText(JobsFilePath));
            var rows = original.RootElement.EnumerateArray().ToDictionary(row => row.GetProperty("id").GetString()!);
            var malformed = JsonSerializer.SerializeToElement(new
            {
                id = "job_malformed1", kind = "export", status = "queued",
                idempotencyKey = "malformed", progress = new { percent = 50 }
            });
            var version = JobSnapshotSafety.TryWriteAtomic(JobsFilePath, JsonSerializer.Serialize(new[]
            {
                rows[pending.Id], malformed, JsonSerializer.SerializeToElement(42), rows[finished.Id]
            }), registry._jobSnapshotVersion);
            check(version.WrittenVersion != null, "Test fixture must replace the original snapshot");

            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            check(restored.FindIdempotentJob("pending") is { Status: "interrupted" } resumed &&
                resumed.Id == pending.Id && resumed.ExportSource == source,
                "An invalid row must not discard recoverable jobs");
            check(restored.FindIdempotentJob("finished") is { Status: "completed", Progress: 100 } completed &&
                completed.Id == finished.Id, "Valid rows after invalid entries must still be restored");
            check(restored.FindIdempotentJob("malformed") == null && restored._jobs.Count == 2,
                "Invalid job rows must not enter the registry");
        }

        internal static void CheckResumeHistory(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var original = registry.CreateJob("export", request, "original", source, out _, out _)!;
            registry.CancelAndPersistJobs();
            string key = original.Id + ":resume";

            string savedSnapshot = JobsFilePath + ".saved";
            File.Move(JobsFilePath, savedSnapshot);
            Directory.CreateDirectory(JobsFilePath);
            var rejected = registry.CreateJob("export", request, key, source, out bool created,
                out string? errorCode, resumedFrom: original);
            check(rejected == null && !created && errorCode == "JOB_PERSIST_FAILED" &&
                original.ResumedJobId == null && registry.FindIdempotentJob(key) == null,
                "a failed resume snapshot must leave the original retryable");
            Directory.Delete(JobsFilePath);
            File.Move(savedSnapshot, JobsFilePath);

            var successor = registry.CreateJob("export", request, key, source, out created,
                out errorCode, resumedFrom: original)!;
            check(created && errorCode == null && original.ResumedJobId == successor.Id,
                "the accepted snapshot must record the successor before acknowledging resume");
            registry.UpdateJob(successor, "completed");
            successor.UpdatedAt = DateTime.UnixEpoch.ToString("o");

            var restarted = new McpHttpServer();
            restarted.RestorePersistedJobs();
            var restoredOriginal = restarted.FindIdempotentJob("original")!;
            var same = restarted.CreateJob("export", request, key, source, out created,
                out errorCode, resumedFrom: restoredOriginal);
            check(!created && errorCode == null && same?.Id == successor.Id,
                "a resume retry after restart must return the original accepted successor");

            for (int i = 0; i < 82; i++)
            {
                var finished = registry.CreateJob("export", request, "history-" + i, source, out _, out _)!;
                registry.UpdateJob(finished, "completed");
            }
            check(!registry._jobs.ContainsKey(successor.Id), "the finished successor should age out of history");
            var expired = registry.CreateJob("export", request, key, source, out created,
                out errorCode, resumedFrom: original);
            check(expired == null && !created && errorCode == "JOB_RESUME_HISTORY_EXPIRED",
                "the original resume must not create a second export after pruning");

            restarted = new McpHttpServer();
            restarted.RestorePersistedJobs();
            restoredOriginal = restarted.FindIdempotentJob("original")!;
            expired = restarted.CreateJob("export", request, key, source, out created,
                out errorCode, resumedFrom: restoredOriginal);
            check(expired == null && !created && errorCode == "JOB_RESUME_HISTORY_EXPIRED" &&
                restoredOriginal.ResumedJobId == successor.Id && restarted.FindIdempotentJob(key) == null,
                "expiry must survive another restart with no successor snapshot");
        }

        internal static void CheckLegacyResumeHistory(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var original = registry.CreateJob("export", request, "legacy", source, out _, out _)!;
            registry.CancelAndPersistJobs();
            string key = original.Id + ":resume";
            var legacy = registry.CreateJob("export", request, key, source, out _, out _)!;
            check(original.ResumedJobId == null, "legacy acceptance had no explicit successor ID");
            var existing = registry.CreateJob("export", request, key, source, out bool created,
                out string? errorCode, resumedFrom: original);
            check(!created && errorCode == null && existing?.Id == legacy.Id, "reuse an existing legacy resume");
            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            check(restored.FindIdempotentJob("legacy")?.ResumedJobId == legacy.Id,
                "a retained legacy successor is persisted when the client retries");
        }

        internal static void CheckSnapshotRetention(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var acceptedIds = new Dictionary<string, string>();
            for (int i = 0; i < 84; i++)
            {
                string key = "pending-" + i;
                var pending = registry.CreateJob("export", request, key, source, out _, out _)!;
                acceptedIds.Add(key, pending.Id);
                if (i == 0) registry.UpdateJob(pending, "running");
            }
            for (int i = 0; i < 82; i++)
            {
                var finished = registry.CreateJob("export", request, "finished-" + i, source, out _, out _)!;
                registry.UpdateJob(finished, "completed");
                finished.UpdatedAt = DateTime.UnixEpoch.AddMinutes(i).ToString("o");
            }
            check(registry._jobs.Values.Count(job => job.Status == "completed") <= 80 &&
                    registry.FindIdempotentJob("finished-0") == null,
                "In-memory pruning must still cap finished history");
            using (var listed = JsonSerializer.SerializeToDocument(registry.ListJobs()))
            {
                var rows = listed.RootElement.GetProperty("jobs").EnumerateArray().ToArray();
                check(rows.Length == acceptedIds.Count &&
                    rows.Select(row => row.GetProperty("job_id").GetString()!).ToHashSet()
                        .SetEquals(acceptedIds.Values),
                    "All queued and running jobs must be discoverable even beyond the usual list limit");
            }
            registry.PersistJobs();

            for (int restart = 0; restart < 2; restart++)
            {
                var restored = new McpHttpServer();
                restored.RestorePersistedJobs();
                string newKey = "new-after-restart-" + restart;
                var next = restored.CreateJob("export", request, newKey, source, out bool created, out string? errorCode);
                check(created && errorCode == null && next != null, "A new job must be accepted after recovery");
                if (next != null)
                    acceptedIds.Add(newKey, next.Id);
                check(acceptedIds.All(entry => restored.FindIdempotentJob(entry.Key) is McpJob job &&
                        job.Id == entry.Value && job.Status == (entry.Key == newKey ? "queued" : "interrupted")),
                    "Recovered work must stay accessible after accepting a new job");
                using var listed = JsonSerializer.SerializeToDocument(restored.ListJobs());
                var rows = listed.RootElement.GetProperty("jobs").EnumerateArray().ToArray();
                check(rows.Length == acceptedIds.Count &&
                    rows.Select(row => row.GetProperty("job_id").GetString()!).ToHashSet()
                        .SetEquals(acceptedIds.Values),
                    "All recovered job IDs must be discoverable after a restart");
                check(restored._jobs.Values.Count(job => job.Status == "completed") == 30 &&
                        restored.FindIdempotentJob("finished-51") == null &&
                        restored.FindIdempotentJob("finished-52") != null,
                    "Only the most recent thirty finished jobs should be kept in history");
                restored.PersistJobs();
            }
        }

        internal static void CheckShutdownWithoutActiveJobs(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var writer = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var queued = writer.CreateJob("export", request, "pending-export", source, out _, out _)!;
            var saved = File.ReadAllBytes(JobsFilePath);

            // With auto-start disabled, YMM4 can exit without ever loading jobs.
            var neverStarted = new McpHttpServer();
            neverStarted.CancelAndPersistJobs();
            check(File.ReadAllBytes(JobsFilePath).SequenceEqual(saved),
                "Shutdown without startup must not overwrite recoverable history");

            var inactive = new McpHttpServer();
            inactive.RestorePersistedJobs();
            check(inactive.FindIdempotentJob("pending-export") is { Status: "interrupted" } restored &&
                  restored.Id == queued.Id, "The original export must still be recoverable");
            writer.CreateJob("export", request, "newer-export", source, out _, out _);
            var newer = File.ReadAllBytes(JobsFilePath);
            inactive.CancelAndPersistJobs();
            check(File.ReadAllBytes(JobsFilePath).SequenceEqual(newer),
                "Shutdown without active work must not write an older snapshot over a newer one");
        }

        internal static void CheckConcurrentRegistryWrites(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var writer = new McpHttpServer();
            var stale = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            writer.RestorePersistedJobs();
            stale.RestorePersistedJobs();
            var first = writer.CreateJob("export", request, "first", source, out _, out _)!;
            var rejected = stale.CreateJob("export", request, "stale", source, out bool created, out string? code);
            check(rejected == null && !created && code == "JOB_SNAPSHOT_CHANGED",
                "two registries starting with no file must not both replace the initial snapshot");

            stale.RestorePersistedJobs();
            check(stale.FindIdempotentJob("first")?.Status == "interrupted",
                "a restart can load the first accepted job");
            writer.UpdateJob(first, "completed", phase: "verify", progress: 100);
            var second = writer.CreateJob("export", request, "second", source, out _, out _)!;
            var newer = File.ReadAllBytes(JobsFilePath);
            rejected = stale.CreateJob("export", request, "stale", source, out created, out code);
            check(rejected == null && !created && code == "JOB_SNAPSHOT_CHANGED" &&
                  stale.FindIdempotentJob("stale") == null && File.ReadAllBytes(JobsFilePath).SequenceEqual(newer),
                "a loaded but older registry cannot acknowledge a write or drop a newer accepted job");
            var interrupted = stale.FindIdempotentJob("first")!;
            rejected = stale.CreateJob("export", request, interrupted.Id + ":resume", source,
                out created, out code, resumedFrom: interrupted);
            check(rejected == null && !created && code == "JOB_SNAPSHOT_CHANGED" &&
                  interrupted.ResumedJobId == null && File.ReadAllBytes(JobsFilePath).SequenceEqual(newer),
                "a stale resume must not record a successor or replace the completed job state");

            stale.RestorePersistedJobs();
            check(stale.FindIdempotentJob("first") is { Status: "completed", Progress: 100 } &&
                  stale.FindIdempotentJob("second")?.Id == second.Id,
                "reloading must refresh existing rows as well as loading new IDs");
            var third = stale.CreateJob("export", request, "third", source, out created, out code);
            check(created && code == null && third != null, "a refreshed registry can accept a new job");
            var refreshed = File.ReadAllBytes(JobsFilePath);

            var cancellation = JsonSerializer.SerializeToElement(writer.CancelJob(second.Id));
            check(cancellation.GetProperty("code").GetString() == "JOB_SNAPSHOT_CHANGED" &&
                  !second.CancelRequested && second.Status == "queued",
                "a stale writer must roll back a cancellation that could not be persisted");
            writer.CancelAndPersistJobs();
            check(File.ReadAllBytes(JobsFilePath).SequenceEqual(refreshed),
                "shutdown of a stale writer must keep jobs accepted by a newer writer");

            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            check(restored.FindIdempotentJob("first")?.Id == first.Id &&
                  restored.FindIdempotentJob("second")?.Id == second.Id &&
                  restored.FindIdempotentJob("third")?.Id == third?.Id,
                "every accepted job ID must still be available after restart");
        }

        internal static void CheckCorruptSnapshot(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            Directory.CreateDirectory(directory);
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var registry = new McpHttpServer();
            foreach (var corrupt in new[] { "[", "{\"status\":\"running\"}" })
            {
                File.WriteAllText(JobsFilePath, corrupt);
                registry.RestorePersistedJobs();
                var rejected = registry.CreateJob("export", request, "corrupt", source, out bool created, out var code);
                check(rejected == null && !created && code == "JOB_SNAPSHOT_CORRUPT" &&
                      File.ReadAllText(JobsFilePath) == corrupt && registry.FindIdempotentJob("corrupt") == null,
                    "malformed JSON and a wrong root type must be reported separately from stale snapshots");
            }

            File.Move(JobsFilePath, JobsFilePath + ".invalid");
            registry.RestorePersistedJobs();
            var job = registry.CreateJob("export", request, "recovered", source, out _, out _)!;
            File.WriteAllText(JobsFilePath, "[");
            var cancellation = JsonSerializer.SerializeToElement(registry.CancelJob(job.Id));
            check(cancellation.GetProperty("code").GetString() == "JOB_SNAPSHOT_CORRUPT" &&
                  job.Status == "queued" && !job.CancelRequested && !job.Cts.IsCancellationRequested &&
                  File.ReadAllText(JobsFilePath) == "[",
                "corruption after startup must preserve the file and reject cancellation before notifying the worker");
        }

        internal static void CheckStoppedListenerRejectsDelayedWrites(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            using var oldListener = new HttpListener();
            using var newListener = new HttpListener();
            var registry = new McpHttpServer { _listener = oldListener };
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var original = registry.CreateJob("export", request, "original", source, out _, out _, oldListener)!;

            registry._listener = null;
            registry.CancelAndPersistJobs();
            var stoppedState = File.ReadAllBytes(JobsFilePath);
            var rejected = registry.CreateJob("export", request, "delayed", source, out bool created,
                out string? code, oldListener);
            check(rejected == null && !created && code == "JOB_LISTENER_STOPPED" &&
                  File.ReadAllBytes(JobsFilePath).SequenceEqual(stoppedState),
                "An enqueue that outlives stop must not modify the durable job state");

            registry._listener = newListener;
            var current = registry.CreateJob("export", request, "current", source, out _, out _, newListener)!;
            var renewedState = File.ReadAllBytes(JobsFilePath);
            string resumeKey = original.Id + ":resume";
            rejected = registry.CreateJob("export", request, resumeKey, source, out created, out code,
                oldListener, resumedFrom: original);
            check(rejected == null && !created && code == "JOB_LISTENER_STOPPED" && original.ResumedJobId == null,
                "A resume from the old listener must not create or link a successor after restart");
            var cancellation = JsonSerializer.SerializeToElement(registry.CancelJob(current.Id, oldListener));
            check(cancellation.GetProperty("code").GetString() == "JOB_LISTENER_STOPPED" &&
                  !current.CancelRequested && File.ReadAllBytes(JobsFilePath).SequenceEqual(renewedState),
                "An old cancellation must not change a current job or its snapshot");

            var successor = registry.CreateJob("export", request, resumeKey, source, out created, out code,
                newListener, resumedFrom: original);
            check(created && code == null && successor?.Id == original.ResumedJobId,
                "A resume from the current listener must work");
            registry.CancelJob(current.Id, newListener);
            check(current.CancelRequested, "A cancellation from the current listener must work");
        }

        internal static void CheckShutdownRetriesPendingJobState(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
            var job = registry.CreateJob("export", request, "finished-export", source, out _, out _)!;
            registry.UpdateJob(job, "running", phase: "render");

            var priorSnapshot = JobsFilePath + ".saved";
            File.Move(JobsFilePath, priorSnapshot);
            Directory.CreateDirectory(JobsFilePath);
            registry.UpdateJob(job, "completed", phase: "verify", progress: 100, result: new { bytes = 123 });
            Directory.Delete(JobsFilePath);
            File.Move(priorSnapshot, JobsFilePath);

            registry.CancelAndPersistJobs();
            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            check(restored.FindIdempotentJob("finished-export") is
                  { Status: "completed", Progress: 100, Result: JsonElement result } &&
                  result.GetProperty("bytes").GetInt32() == 123,
                "Shutdown must retry a failed write of the last job's completed state");
            restored.CreateJob("export", request, "newer-export", source, out _, out _);
            var newer = File.ReadAllBytes(JobsFilePath);
            registry.CancelAndPersistJobs();
            check(File.ReadAllBytes(JobsFilePath).SequenceEqual(newer),
                "A successful retry must leave a second idle shutdown with nothing to persist");
        }

        internal static void CheckCancellationPersistence(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            foreach (var status in new[] { "queued", "running" })
            {
                McpSettings.DirectoryPath = Path.Combine(directory, status);
                var registry = new McpHttpServer();
                var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };
                var job = registry.CreateJob("export", request, "test", source, out _, out _)!;
                if (status == "running")
                    registry.UpdateJob(job, "running", phase: "export", progress: 25, message: "Exporting");
                var before = (job.Status, job.Phase, job.Progress, job.Message, job.UpdatedAt);
                bool persistedBeforeCancellation = false;
                using var notification = job.Cts.Token.Register(() =>
                {
                    using var saved = JsonDocument.Parse(File.ReadAllText(JobsFilePath));
                    var row = saved.RootElement.EnumerateArray()
                        .Single(item => item.GetProperty("id").GetString() == job.Id);
                    persistedBeforeCancellation = row.GetProperty("cancelRequested").GetBoolean()
                        && row.GetProperty("status").GetString() == (status == "queued" ? "cancelled" : "running");
                });

                // Make atomic replacement fail while retaining the previously accepted snapshot.
                string backup = JobsFilePath + ".saved";
                File.Move(JobsFilePath, backup);
                Directory.CreateDirectory(JobsFilePath);
                var rejection = JsonSerializer.SerializeToElement(registry.CancelJob(job.Id));
                check(!job.CancelRequested && !job.Cts.IsCancellationRequested &&
                    before == (job.Status, job.Phase, job.Progress, job.Message, job.UpdatedAt),
                    "A failed cancellation write must leave the " + status + " job untouched");
                check(rejection.GetProperty("code").GetString() == "JOB_PERSIST_FAILED",
                    "A failed cancellation write must report a retryable persistence error");

                Directory.Delete(JobsFilePath);
                File.Move(backup, JobsFilePath);
                registry.CancelJob(job.Id);
                check(job.CancelRequested && job.Cts.IsCancellationRequested && persistedBeforeCancellation,
                    "A cancellation retry must save the request before notifying the worker");
            }
        }

        internal static async Task CheckCancellation(string directory, ExportProjectIdentity source,
            Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };

            var queued = registry.CreateJob("export", request, "queued-export", source, out _, out _)!;
            registry.CancelJob(queued.Id);
            check(queued.Status == "cancelled" && queued.Phase == "cancelled" && queued.CancelRequested,
                "A cancelled queued job must immediately expose a consistent terminal state");
            bool invoked = false;
            await registry.RunJob(queued, (_, _) =>
                {
                    invoked = true;
                    return Task.CompletedTask;
                })
                .WaitAsync(TimeSpan.FromSeconds(10));
            check(!invoked && queued.Status == "cancelled" && queued.Progress == 0,
                "A worker scheduled after queued cancellation must not report running progress");

            var completing = registry.CreateJob("export", request, "completed-export", source, out _, out _)!;
            registry.UpdateJob(completing, "running");
            using (completing.Cts.Token.Register(() => registry.UpdateJob(
                completing, "completed", phase: "verify", progress: 100, message: "Verified output")))
            {
                registry.CancelJob(completing.Id);
            }
            check(completing.Status == "completed" && completing.Phase == "verify" &&
                completing.Progress == 100 && completing.Message == "Verified output",
                "A cancellation request must preserve a concurrent verified completion");

            var running = registry.CreateJob("export", request, "interrupted-export", source, out _, out _)!;
            var began = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            using var testDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(20));
            var worker = registry.RunJob(running, async (_, token) =>
            {
                using var stop = CancellationTokenSource.CreateLinkedTokenSource(token, testDeadline.Token);
                began.SetResult(true);
                await Task.Delay(Timeout.Infinite, stop.Token);
            });
            await began.Task.WaitAsync(TimeSpan.FromSeconds(10));
            registry.CancelAndPersistJobs();
            await worker.WaitAsync(TimeSpan.FromSeconds(10));
            check(running.Status == "interrupted" && running.Phase == "interrupted" &&
                running.ErrorCode == "JOB_INTERRUPTED",
                "A worker unwinding after shutdown must not overwrite the interrupted state");
            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            check(restored.FindIdempotentJob("interrupted-export")?.Status == "interrupted" &&
                restored.FindIdempotentJob("queued-export")?.Status == "cancelled" &&
                restored.FindIdempotentJob("completed-export")?.Status == "completed",
                "A restart must retain the distinct terminal states");
            check(restored.FindIdempotentJob("queued-export") is { CancelRequested: true } &&
                restored.FindIdempotentJob("completed-export") is { CancelRequested: true } &&
                restored.FindIdempotentJob("interrupted-export") is { CancelRequested: false },
                "A restart must retain user cancellation requests independently of the job status");
        }
    }

    internal static class McpSettings
    {
        public static string DirectoryPath { get; set; } = "";
        public static void PrepareDirectory() => Directory.CreateDirectory(DirectoryPath);
    }
}
