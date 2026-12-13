using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace YMM4McpPlugin
{
    public partial class McpHttpServer
    {
        private const int PersistedJobHistoryLimit = 30;
        private const int RecentJobListLimit = 50;
        private static readonly Regex JobIdPattern = new("^job_[A-Za-z0-9]{8,64}$", RegexOptions.Compiled);
        private static readonly JsonSerializerOptions JobJson = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            WriteIndented = true
        };
        private readonly object _jobsLock = new();
        private readonly object _persistJobsLock = new();
        private readonly Dictionary<string, McpJob> _jobs = new();
        private readonly Dictionary<string, string> _jobKeys = new();
        // Protected by _jobsLock. Restoring a snapshot is not a local edit.
        private bool _jobsNeedPersistence;
        private string? _jobSnapshotVersion;

        private static string JobsFilePath => Path.Combine(McpSettings.DirectoryPath, "jobs.json");

        private static bool IsNonBlockingPost(string path)
            => path.Equals("/api/project/export", StringComparison.OrdinalIgnoreCase)
               || path.StartsWith("/api/jobs", StringComparison.OrdinalIgnoreCase);

        private async Task<object?> TryRouteJobs(HttpListenerRequest req, string path, HttpListener listener)
        {
            if (path.Equals("/api/project/export", StringComparison.OrdinalIgnoreCase) && req.HttpMethod == "POST")
                return await EnqueueExport(req, listener);
            if (!path.StartsWith("/api/jobs", StringComparison.OrdinalIgnoreCase))
                return null;
            if (path.Equals("/api/jobs", StringComparison.OrdinalIgnoreCase) || path.Equals("/api/jobs/", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod == "GET") return ListJobs();
                if (req.HttpMethod == "POST") return await EnqueueExport(req, listener);
                throw new ArgumentException("Unsupported jobs method");
            }
            var rest = path.Length > 10 ? path[10..].Trim('/') : "";
            var parts = rest.Split('/', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0 || !JobIdPattern.IsMatch(parts[0]))
                throw new ArgumentException("job id is invalid");
            string id = parts[0];
            if (parts.Length == 1 && req.HttpMethod == "GET")
                return GetJob(id);
            if (parts.Length == 2 && parts[1].Equals("cancel", StringComparison.OrdinalIgnoreCase) && req.HttpMethod == "POST")
                return CancelJob(id, listener);
            if (parts.Length == 2 && parts[1].Equals("resume", StringComparison.OrdinalIgnoreCase) && req.HttpMethod == "POST")
                return ResumeJob(id, listener);
            return Failure("NOT_FOUND", "Unknown jobs path");
        }

        private object ListJobs()
        {
            lock (_jobsLock)
            {
                var recovery = _jobs.Values.Where(NeedsRecoverySnapshot).ToArray();
                int historySlots = Math.Max(0, RecentJobListLimit - recovery.Length);
                var history = _jobs.Values.Where(job => !NeedsRecoverySnapshot(job))
                    .OrderByDescending(job => job.UpdatedAt, StringComparer.Ordinal)
                    .Take(historySlots);
                return new
                {
                    success = true,
                    jobs = recovery.Concat(history)
                        .OrderByDescending(job => job.UpdatedAt, StringComparer.Ordinal)
                        .Select(DescribeJob)
                        .ToArray()
                };
            }
        }

        private object GetJob(string id)
        {
            lock (_jobsLock)
            {
                if (!_jobs.TryGetValue(id, out var job))
                    return Failure("JOB_NOT_FOUND", "ジョブが見つかりません: " + id);
                return DescribeJob(job);
            }
        }

        private static object JobListenerStopped()
            => Failure("JOB_LISTENER_STOPPED", "要求を受信したMCPサーバーが停止したため、ジョブを変更しませんでした");

        private object CancelJob(string id, HttpListener? listener)
        {
            McpJob? job;
            lock (_persistJobsLock)
            lock (_jobsLock)
            {
                if (!ReferenceEquals(listener, _listener))
                    return JobListenerStopped();
                if (!_jobs.TryGetValue(id, out job))
                    return Failure("JOB_NOT_FOUND", "ジョブが見つかりません: " + id);
                if (!IsActiveJob(job) || job.CancelRequested)
                    return DescribeJob(job);
                var before = (job.Status, job.Phase, job.Message, job.UpdatedAt);
                job.CancelRequested = true;
                if (job.Status == "queued")
                {
                    job.Status = "cancelled";
                    job.Phase = "cancelled";
                }
                job.Message = "キャンセル要求を受け付けました";
                job.UpdatedAt = DateTime.UtcNow.ToString("o");
                // The worker must only observe an accepted cancellation after it is durable.
                if (WriteJobsSnapshot(_jobs.Values) is string errorCode)
                {
                    (job.Status, job.Phase, job.Message, job.UpdatedAt) = before;
                    job.CancelRequested = false;
                    return JobPersistenceFailure(errorCode, "キャンセル要求を保存できなかったため、ジョブは中止していません");
                }
            }
            // Cancellation callbacks can update the job, so signal outside both locks.
            try { job.Cts.Cancel(); } catch { }
            lock (_jobsLock)
                return DescribeJob(job);
        }

        private object ResumeJob(string id, HttpListener listener)
        {
            McpJob job;
            lock (_jobsLock)
            {
                if (!_jobs.TryGetValue(id, out job!))
                    return Failure("JOB_NOT_FOUND", "ジョブが見つかりません: " + id);
                if (job.Status is "queued" or "running")
                    return DescribeJob(job);
                if (job.Kind != "export")
                    return Failure("JOB_NOT_RESUMABLE", "このジョブ種別は再開できません");
                if (job.Status is not ("failed" or "interrupted" or "cancelled"))
                    return Failure("JOB_NOT_RESUMABLE", "完了済みジョブは再開できません");
            }
            return RestartExport(job, listener);
        }

        private void RestorePersistedJobs()
        {
            try
            {
                lock (_persistJobsLock)
                lock (_jobsLock)
                {
                    if (_jobsNeedPersistence || _jobs.Values.Any(IsActiveJob)) return;
                    var saved = JobSnapshotSafety.ReadSnapshot(JobsFilePath);
                    if (saved is not { } snapshot || snapshot.Version == _jobSnapshotVersion) return;
                    using var snapshots = ParseJobSnapshot(snapshot.Content);
                    IEnumerable<JsonElement> rows = snapshots.RootElement.ValueKind == JsonValueKind.Null
                        ? Enumerable.Empty<JsonElement>()
                        : snapshots.RootElement.EnumerateArray();
                    foreach (var job in _jobs.Values)
                        job.Cts.Dispose();
                    _jobs.Clear();
                    _jobKeys.Clear();
                    foreach (var row in rows)
                    {
                        if (row.ValueKind != JsonValueKind.Object) continue;
                        try
                        {
                            // Deserialize independently so one corrupt row cannot discard valid jobs.
                            var snap = row.Deserialize<JobSnapshot>(JobJson);
                            if (snap == null || !JobSnapshotSafety.IsRestorable(
                                snap.Id, snap.Kind, snap.Status, snap.IdempotencyKey)
                                || _jobs.ContainsKey(snap.Id))
                                continue;
                            var job = snap.ToJob();
                            if (IsActiveJob(job))
                            {
                                job.Status = "interrupted";
                                job.Phase = "interrupted";
                                job.Message = "YMM4再起動により中断されました。resumeで再投入できます";
                                job.ErrorCode = "JOB_INTERRUPTED";
                            }
                            _jobs[job.Id] = job;
                            if (!string.IsNullOrEmpty(job.IdempotencyKey))
                                _jobKeys[job.IdempotencyKey] = job.Id;
                        }
                        catch (JsonException)
                        {
                            // Ignore this malformed row; retain other jobs.
                        }
                    }
                    _jobSnapshotVersion = snapshot.Version;
                }
            }
            catch (Exception ex) { Log("ジョブ復元に失敗: " + ex.Message); }
        }

        private void CancelAndPersistJobs()
        {
            List<McpJob> running;
            lock (_jobsLock)
            {
                running = _jobs.Values.Where(IsActiveJob).ToList();
                // Exit also runs before startup and after an earlier stop.
                // An unchanged idle registry can be stale, but an earlier
                // local write may have failed and still need a retry.
                if (running.Count == 0 && !_jobsNeedPersistence) return;
                // Record the shutdown before cancellation wakes old workers.
                foreach (var job in running)
                {
                    job.Status = "interrupted";
                    job.Phase = "interrupted";
                    job.Message = "サーバー停止により中断";
                    job.ErrorCode = "JOB_INTERRUPTED";
                    job.UpdatedAt = DateTime.UtcNow.ToString("o");
                }
                _jobsNeedPersistence = true;
            }
            foreach (var job in running)
            {
                try { job.Cts.Cancel(); } catch { }
            }
            PersistJobs();
        }

        private void PersistJobs()
        {
            // Serialize snapshot creation and disk replacement together. Otherwise
            // concurrent progress updates can publish older state after newer state.
            lock (_persistJobsLock)
            {
                lock (_jobsLock)
                {
                    if (_jobsNeedPersistence)
                        WriteJobsSnapshot(_jobs.Values);
                }
            }
        }

        private static object JobPersistenceFailure(string errorCode, string message)
            => Failure(errorCode, errorCode switch
            {
                "JOB_SNAPSHOT_CHANGED" =>
                    "ジョブ履歴が別のインスタンスで更新されました。使用中のジョブを確認し、YMM4を再起動してください",
                "JOB_SNAPSHOT_CORRUPT" =>
                    "ジョブ履歴を読み取れません。YMM4を終了し、次のファイルをバックアップして修復するか、別名に移してから再起動してください: " + JobsFilePath,
                _ => message
            });

        private static JsonDocument ParseJobSnapshot(string content)
        {
            var snapshot = JsonDocument.Parse(content);
            if (snapshot.RootElement.ValueKind is JsonValueKind.Array or JsonValueKind.Null)
                return snapshot;
            snapshot.Dispose();
            throw new JsonException("The job snapshot must contain a job array.");
        }

        private string? WriteJobsSnapshot(IEnumerable<McpJob> jobs, McpJob? resumedFrom = null,
            string? resumedJobId = null)
        {
            try
            {
                McpSettings.PrepareDirectory();
                // Retention for finished history must not evict recoverable work.
                var ordered = jobs.OrderByDescending(job => job.UpdatedAt, StringComparer.Ordinal).ToArray();
                var snapshots = ordered.Where(NeedsRecoverySnapshot)
                    .Concat(ordered.Where(job => !NeedsRecoverySnapshot(job)).Take(PersistedJobHistoryLimit))
                    .Select(job => JobSnapshot.From(job,
                        ReferenceEquals(job, resumedFrom) ? resumedJobId : job.ResumedJobId))
                    .ToArray();
                var write = JobSnapshotSafety.TryWriteAtomic(
                    JobsFilePath, JsonSerializer.Serialize(snapshots, JobJson), _jobSnapshotVersion);
                if (write.WrittenVersion == null)
                {
                    if (write.ConflictingContent is string current)
                    {
                        try { using var snapshot = ParseJobSnapshot(current); }
                        catch (JsonException ex)
                        {
                            Log("ジョブ保存に失敗: 履歴ファイルを読み取れません: " + ex.Message);
                            return "JOB_SNAPSHOT_CORRUPT";
                        }
                    }
                    Log("ジョブ保存に失敗: 別のインスタンスによって履歴が更新されています");
                    return "JOB_SNAPSHOT_CHANGED";
                }
                _jobSnapshotVersion = write.WrittenVersion;
                _jobsNeedPersistence = false;
                return null;
            }
            catch (Exception ex)
            {
                Log("ジョブ保存に失敗: " + ex.Message);
                return "JOB_PERSIST_FAILED";
            }
        }

        private static bool NeedsRecoverySnapshot(McpJob job)
            => job.Status is "queued" or "running" or "interrupted";

        private McpJob? FindIdempotentJob(string? key)
        {
            if (string.IsNullOrEmpty(key)) return null;
            lock (_jobsLock)
            {
                if (_jobKeys.TryGetValue(key, out var id) && _jobs.TryGetValue(id, out var job))
                    return job;
            }
            return null;
        }

        private McpJob? CreateJob(string kind, Dictionary<string, object?> request, string? idempotencyKey,
            ExportProjectIdentity source,
            out bool created, out string? errorCode, HttpListener? listener, McpJob? resumedFrom = null)
        {
            lock (_persistJobsLock)
            lock (_jobsLock)
            {
                created = false;
                errorCode = null;
                // Stop clears the listener before inspecting active jobs under
                // this lock. A write is either included in shutdown or refused.
                if (!ReferenceEquals(listener, _listener))
                {
                    errorCode = "JOB_LISTENER_STOPPED";
                    return null;
                }
                if (resumedFrom != null)
                {
                    if (!_jobs.TryGetValue(resumedFrom.Id, out var previous) || !ReferenceEquals(previous, resumedFrom))
                    {
                        errorCode = "JOB_NOT_FOUND";
                        return null;
                    }
                    if (resumedFrom.ResumedJobId is string successorId)
                    {
                        if (_jobs.TryGetValue(successorId, out var successor)
                            && successor.IdempotencyKey == idempotencyKey
                            && SameJobRequest(successor, kind, request, source))
                            return successor;
                        errorCode = "JOB_RESUME_HISTORY_EXPIRED";
                        return null;
                    }
                }
                if (!string.IsNullOrEmpty(idempotencyKey) && _jobKeys.TryGetValue(idempotencyKey, out var existingId)
                    && _jobs.TryGetValue(existingId, out var existing))
                {
                    if (!SameJobRequest(existing, kind, request, source))
                    {
                        errorCode = "IDEMPOTENCY_KEY_CONFLICT";
                        return null;
                    }
                    // An older snapshot can still have a retained successor
                    // indexed by the original synthetic resume key.
                    if (resumedFrom != null)
                    {
                        errorCode = WriteJobsSnapshot(_jobs.Values, resumedFrom, existing.Id);
                        if (errorCode != null) return null;
                        resumedFrom.ResumedJobId = existing.Id;
                    }
                    return existing;
                }
                var job = new McpJob
                {
                    Id = "job_" + Guid.NewGuid().ToString("N"),
                    Kind = kind,
                    Status = "queued",
                    Phase = "queued",
                    CreatedAt = DateTime.UtcNow.ToString("o"),
                    UpdatedAt = DateTime.UtcNow.ToString("o"),
                    IdempotencyKey = idempotencyKey,
                    ExportSource = source,
                    Request = request
                };
                // Publish only after saving. An idempotent retry may otherwise
                // return this job before the worker has recorded it on disk.
                errorCode = WriteJobsSnapshot(_jobs.Values.Prepend(job), resumedFrom, job.Id);
                if (errorCode != null)
                {
                    job.Cts.Dispose();
                    return null;
                }
                if (resumedFrom != null)
                    resumedFrom.ResumedJobId = job.Id;
                _jobs[job.Id] = job;
                if (!string.IsNullOrEmpty(idempotencyKey))
                    _jobKeys[idempotencyKey] = job.Id;
                PruneJobsLocked();
                created = true;
                return job;
            }
        }

        private void PruneJobsLocked()
        {
            if (_jobs.Count <= 80) return;
            var history = _jobs.Values.Where(job => !NeedsRecoverySnapshot(job)).ToArray();
            if (history.Length <= 80) return;
            foreach (var old in history.OrderBy(job => job.UpdatedAt, StringComparer.Ordinal).Take(history.Length - 50))
            {
                _jobs.Remove(old.Id);
                if (!string.IsNullOrEmpty(old.IdempotencyKey))
                    _jobKeys.Remove(old.IdempotencyKey);
                old.Cts.Dispose();
            }
        }

        private static bool IsActiveJob(McpJob job) => job.Status is "queued" or "running";

        private bool UpdateJob(McpJob job, string? status = null, string? phase = null, int? progress = null,
            string? message = null, string? error = null, string? errorCode = null, object? result = null, object? checkpoint = null)
        {
            lock (_jobsLock)
            {
                if (!IsActiveJob(job)) return false;
                if (status != null) job.Status = status;
                if (phase != null) job.Phase = phase;
                if (progress != null) job.Progress = Math.Clamp(progress.Value, 0, 100);
                if (message != null) job.Message = message;
                if (error != null) job.Error = error;
                if (errorCode != null) job.ErrorCode = errorCode;
                if (result != null) job.Result = result;
                if (checkpoint != null) job.Checkpoint = checkpoint;
                job.UpdatedAt = DateTime.UtcNow.ToString("o");
                _jobsNeedPersistence = true;
            }
            PersistJobs();
            return true;
        }

        private Task RunJob(McpJob job, Func<McpJob, CancellationToken, Task> work)
        {
            return Task.Run(async () =>
            {
                try
                {
                    if (!UpdateJob(job, "running", phase: "waiting_for_edit_lock", progress: 1, message: "編集ロック待ち"))
                        return;
                    await _editGate.WaitAsync(job.Cts.Token);
                    try
                    {
                        lock (_jobsLock)
                        {
                            if (!IsActiveJob(job)) return;
                            if (job.CancelRequested) throw new OperationCanceledException(job.Cts.Token);
                        }
                        await work(job, job.Cts.Token);
                    }
                    finally
                    {
                        _editGate.Release();
                    }
                }
                catch (OperationCanceledException)
                {
                    UpdateJob(job, "cancelled", phase: "cancelled", message: "キャンセルされました");
                }
                catch (Exception ex)
                {
                    UpdateJob(job, "failed", phase: "failed",
                        message: ex.InnerException?.Message ?? ex.Message,
                        error: ex.InnerException?.Message ?? ex.Message,
                        errorCode: ex is ArgumentException ? "INVALID_ARGUMENT" : "JOB_FAILED");
                }
            });
        }

        private static object DescribeJob(McpJob job) => new
        {
            success = job.Status is "completed" or "queued" or "running",
            job_id = job.Id,
            kind = job.Kind,
            status = job.Status,
            phase = job.Phase,
            progress = job.Progress,
            message = job.Message,
            error = job.Error,
            error_code = job.ErrorCode,
            created_at = job.CreatedAt,
            updated_at = job.UpdatedAt,
            idempotency_key = job.IdempotencyKey,
            resumed_job_id = job.ResumedJobId,
            source_project_path = job.ExportSource?.ProjectPath,
            request = job.Request,
            checkpoint = job.Checkpoint,
            result = job.Result,
            cancel_requested = job.CancelRequested
        };

        internal sealed class McpJob
        {
            public string Id { get; init; } = "";
            public string Kind { get; init; } = "";
            public string Status { get; set; } = "queued";
            public string Phase { get; set; } = "queued";
            public int Progress { get; set; }
            public string Message { get; set; } = "";
            public string? Error { get; set; }
            public string? ErrorCode { get; set; }
            public string CreatedAt { get; init; } = "";
            public string UpdatedAt { get; set; } = "";
            public string? IdempotencyKey { get; init; }
            public string? ResumedJobId { get; set; }
            public ExportProjectIdentity? ExportSource { get; init; }
            public Dictionary<string, object?> Request { get; init; } = new();
            public object? Result { get; set; }
            public object? Checkpoint { get; set; }
            public bool CancelRequested { get; set; }
            public CancellationTokenSource Cts { get; } = new();
        }

        private sealed class JobSnapshot
        {
            public string Id { get; set; } = "";
            public string Kind { get; set; } = "";
            public string Status { get; set; } = "";
            public string Phase { get; set; } = "";
            public int Progress { get; set; }
            public string Message { get; set; } = "";
            public string? Error { get; set; }
            public string? ErrorCode { get; set; }
            public string CreatedAt { get; set; } = "";
            public string UpdatedAt { get; set; } = "";
            public string? IdempotencyKey { get; set; }
            public string? ResumedJobId { get; set; }
            public JsonElement? ExportSource { get; set; }
            public Dictionary<string, JsonElement>? Request { get; set; }
            public JsonElement? Result { get; set; }
            public JsonElement? Checkpoint { get; set; }
            public bool CancelRequested { get; set; }

            public static JobSnapshot From(McpJob job, string? resumedJobId) => new()
            {
                Id = job.Id,
                Kind = job.Kind,
                Status = job.Status,
                Phase = job.Phase,
                Progress = job.Progress,
                Message = job.Message,
                Error = job.Error,
                ErrorCode = job.ErrorCode,
                CreatedAt = job.CreatedAt,
                UpdatedAt = job.UpdatedAt,
                IdempotencyKey = job.IdempotencyKey,
                ResumedJobId = resumedJobId,
                ExportSource = job.ExportSource == null ? null : JsonSerializer.SerializeToElement(job.ExportSource, JobJson),
                Request = JsonSerializer.SerializeToElement(job.Request).Deserialize<Dictionary<string, JsonElement>>(),
                Result = job.Result == null ? null : JsonSerializer.SerializeToElement(job.Result),
                Checkpoint = job.Checkpoint == null ? null : JsonSerializer.SerializeToElement(job.Checkpoint),
                CancelRequested = job.CancelRequested
            };

            public McpJob ToJob()
            {
                var request = new Dictionary<string, object?>();
                if (Request != null)
                {
                    foreach (var kv in Request)
                        request[kv.Key] = kv.Value.ValueKind == JsonValueKind.Undefined ? null : kv.Value;
                }
                return new McpJob
                {
                    Id = Id,
                    Kind = Kind,
                    Status = Status,
                    Phase = Phase,
                    Progress = Progress,
                    Message = Message,
                    Error = Error,
                    ErrorCode = ErrorCode,
                    CreatedAt = CreatedAt,
                    UpdatedAt = UpdatedAt,
                    IdempotencyKey = IdempotencyKey,
                    ResumedJobId = ResumedJobId,
                    ExportSource = ExportProjectIdentity.ReadSnapshot(ExportSource, JobJson),
                    Request = request,
                    Result = Result is JsonElement r && r.ValueKind is not JsonValueKind.Undefined and not JsonValueKind.Null ? r : null,
                    Checkpoint = Checkpoint is JsonElement c && c.ValueKind is not JsonValueKind.Undefined and not JsonValueKind.Null ? c : null,
                    CancelRequested = CancelRequested
                };
            }
        }
    }
}
