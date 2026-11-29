using System.Net;
using System.Text.Json;

namespace YMM4McpPlugin
{
    // Compile the production job registry without loading the YMM4 UI.
    public partial class McpHttpServer
    {
        private readonly SemaphoreSlim _editGate = new(1);

        private static object Failure(string code, string message) => new { code, message };
        private void Log(string message) { }
        private Task<object> EnqueueExport(HttpListenerRequest request) => throw new NotSupportedException();
        private object RestartExport(McpJob job) => throw new NotSupportedException();
        private static bool SameJobRequest(McpJob job, string kind, Dictionary<string, object?> request,
            ExportProjectIdentity source) => job.Kind == kind && job.ExportSource == source
                && job.Request["output_path"]?.ToString() == request["output_path"]?.ToString();

        internal static void CheckAcceptance(string directory, ExportProjectIdentity source, Action<bool, string> check)
        {
            McpSettings.DirectoryPath = directory;
            var registry = new McpHttpServer();
            var request = new Dictionary<string, object?> { ["output_path"] = Path.Combine(directory, "export.mp4") };

            // A directory with the destination name rejects the atomic file replacement.
            Directory.CreateDirectory(JobsFilePath);
            var rejected = registry.CreateJob("export", request, "export-test", source,
                out bool created, out bool conflict);
            check(rejected == null && !created && !conflict && registry.FindIdempotentJob("export-test") == null,
                "a job whose first snapshot failed must not be registered or acknowledged");
            Directory.Delete(JobsFilePath);

            // Start no worker. The accepted job must already survive an immediate restart.
            var accepted = registry.CreateJob("export", request, "export-test", source, out created, out conflict);
            check(accepted != null && created && !conflict, "the same key must remain retryable after a failed write");
            var restored = new McpHttpServer();
            restored.RestorePersistedJobs();
            var pending = restored.FindIdempotentJob("export-test");
            check(pending != null && pending.Id == accepted!.Id && pending.Status == "interrupted",
                "the accepted job ID must be recoverable before the export worker runs");

            var retried = registry.CreateJob("export", request, "export-test", source, out created, out conflict);
            check(ReferenceEquals(retried, accepted) && !created && !conflict,
                "retrying an accepted request must return the original job");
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
                var next = restored.CreateJob("export", request, newKey, source, out bool created, out bool conflict);
                check(created && !conflict && next != null, "A new job must be accepted after recovery");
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
