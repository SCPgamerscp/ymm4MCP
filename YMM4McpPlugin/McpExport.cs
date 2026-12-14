using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;

namespace YMM4McpPlugin
{
    public partial class McpHttpServer
    {
        private static readonly HashSet<string> ExportFormats = new(StringComparer.OrdinalIgnoreCase)
            { "mp4", "wav", "avi", "mov", "mkv", "webm" };
        private static readonly string[] ExportMethodHints =
            { "OutputAsync", "ExportAsync", "RenderAsync", "StartOutput", "Output", "Export", "Render", "SaveVideo", "EncodeAsync" };
        private static readonly string[] PathPropertyHints =
            { "OutputPath", "OutputFilePath", "FilePath", "FileName", "Path", "SavePath", "Destination" };
        private static readonly string[] OpenMethodHints =
            { "OpenProject", "Open", "LoadProject", "Load", "OpenFile" };
        private static readonly string[] SaveAsMethodHints =
            { "SaveAsProject", "SaveProjectAs", "SaveAs", "SaveProject" };
        private static readonly Guid ExportSessionId = Guid.NewGuid();
        // The HTTP listener can restart while a native export is still alive.
        private static readonly NativeExportTaskTracker NativeExports = new();
        private static readonly ConditionalWeakTable<object, ExportTimelineToken> ExportTimelines = new();

        private sealed class ExportTimelineToken
        {
            public Guid Id { get; } = Guid.NewGuid();
        }

        private static Guid? ReadNativeExportTimelineId(object timeline)
        {
            // The Timeline.ID GUID is stored in the .ymmp file.
            var value = GetPropObj(timeline, "ID");
            if (value is Guid id && id != Guid.Empty) return id;
            if (value is string text && Guid.TryParse(text, out Guid parsed) && parsed != Guid.Empty)
                return parsed;
            return null;
        }

        private ExportProjectIdentity? CaptureExportProject()
        {
            var vm = GetMainViewModel();
            if (vm == null) return null;
            var timelineViewModel = GetPropObj(vm, "ActiveTimelineViewModel");
            var timeline = timelineViewModel == null ? null : GetPropObj(timelineViewModel, "timeline");
            if (timeline == null) return null;
            var model = GetMainModel(vm);
            string? path = GetPropValue(vm, "ProjectFilePath")?.ToString() ??
                (model == null ? null : GetPropObj(model, "ProjectFilePath")?.ToString());
            var saved = GetPropValue(vm, "IsSaved") ?? (model == null ? null : GetPropValue(model, "IsSaved"));
            var identity = new ExportProjectIdentity(ExportSessionId,
                ExportTimelines.GetValue(timeline, static _ => new ExportTimelineToken()).Id,
                string.IsNullOrWhiteSpace(path) ? null : path, saved is true,
                ReadNativeExportTimelineId(timeline));
            return identity.IsKnown ? identity : null;
        }

        private async Task<object> EnqueueExport(HttpListenerRequest req, HttpListener listener)
        {
            var body = await ReadBody(req);
            var parsed = ParseExportRequest(body);
            var source = Application.Current.Dispatcher.Invoke(CaptureExportProject);
            if (source == null)
                return Failure("EXPORT_PROJECT_UNAVAILABLE", "書き出し元のタイムラインを確認できません");
            var request = new Dictionary<string, object?>
            {
                ["output_path"] = parsed.path,
                ["format"] = parsed.format,
                ["overwrite"] = parsed.overwrite,
                ["timeout_seconds"] = parsed.timeout
            };
            var existing = FindIdempotentJob(parsed.key);
            if (existing != null)
                return SameJobRequest(existing, "export", request, source)
                    ? DescribeJob(existing)
                    : Failure("IDEMPOTENCY_KEY_CONFLICT", "idempotency_key は別の書き出し要求に使用されています");
            if (ExportInvocationPolicy.CaptureOutputBaseline(parsed.path, parsed.overwrite, out _) is { } destinationError)
                return Failure(destinationError, ExportDestinationFailureMessage(destinationError, parsed.path));

            var job = CreateJob("export", request, parsed.key, source, out bool created, out string? errorCode, listener);
            if (errorCode == "JOB_LISTENER_STOPPED")
                return JobListenerStopped();
            if (errorCode == "IDEMPOTENCY_KEY_CONFLICT")
                return Failure("IDEMPOTENCY_KEY_CONFLICT", "idempotency_key は別の書き出し要求に使用されています");
            if (job == null)
                return JobPersistenceFailure(errorCode ?? "JOB_PERSIST_FAILED",
                    "書き出しジョブを保存できなかったため、開始しませんでした");
            if (created)
                _ = RunJob(job, (running, token) => ExecuteExportJob(running, parsed.path, parsed.format, parsed.timeout, token));
            return DescribeJob(job);
        }

        private object RestartExport(McpJob previous, HttpListener listener)
        {
            var source = previous.ExportSource;
            if (source == null || !source.IsKnown)
                return Failure("EXPORT_PROJECT_UNVERIFIED", "書き出し元の記録がないため、新しいジョブとして投入してください");
            if (source.SessionId != ExportSessionId && !source.CanResumeAfterRestart)
                return Failure("EXPORT_PROJECT_UNVERIFIED", "再起動前のタイムラインを特定できないため、新しいジョブとして投入してください");
            string path = RequestString(previous.Request, "output_path");
            string format = RequestString(previous.Request, "format");
            if (string.IsNullOrEmpty(format)) format = "mp4";
            int timeout = RequestInt(previous.Request, "timeout_seconds", 1800);
            if (string.IsNullOrEmpty(path))
                return Failure("JOB_NOT_RESUMABLE", "元の出力パスが残っていません");
            var request = new Dictionary<string, object?>(previous.Request);
            // The predecessor ID makes repeated resume calls idempotent even when the
            // original request had no key. A failed successor can itself be resumed.
            var job = CreateJob("export", request, previous.Id + ":resume", source,
                out bool created, out string? errorCode, listener, resumedFrom: previous);
            if (errorCode == "JOB_LISTENER_STOPPED")
                return JobListenerStopped();
            if (errorCode == "JOB_RESUME_HISTORY_EXPIRED")
                return Failure(errorCode, "再開先の履歴が保持期間を過ぎました。同じジョブを再投入しません");
            if (errorCode == "JOB_NOT_FOUND")
                return Failure(errorCode, "元のジョブの履歴が見つかりません: " + previous.Id);
            if (errorCode == "IDEMPOTENCY_KEY_CONFLICT")
                return Failure(errorCode, "再開キーは別の書き出し要求に使用されています");
            if (job == null)
                return JobPersistenceFailure(errorCode ?? "JOB_PERSIST_FAILED",
                    "再開ジョブを保存できなかったため、開始しませんでした");
            if (created)
                _ = RunJob(job, (running, token) => ExecuteExportJob(running, path, format, timeout, token));
            return DescribeJob(job);
        }

        private async Task ExecuteExportJob(McpJob job, string outputPath, string format, int timeoutSeconds, CancellationToken token)
        {
            var finished = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            try { await RunExportAndVerify(job, outputPath, format, timeoutSeconds, finished.Task, token); }
            finally { finished.SetResult(); }
        }

        private static string ExportDestinationFailureMessage(string? code, string path) =>
            code == "DIRECTORY_NOT_FOUND"
                ? "出力先フォルダがありません: " + Path.GetDirectoryName(path)
                : "出力先に既存のファイルまたはフォルダがあります";

        private async Task RunExportAndVerify(McpJob job, string outputPath, string format, int timeoutSeconds,
            Task finished, CancellationToken token)
        {
            if (!UpdateJob(job, "running", phase: "prepare", progress: 5, message: "出力パイプラインを探索中",
                checkpoint: new { output_path = outputPath, format }))
                return;
            // The timeout covers native invocation AND file verification, not just
            // the period after a native asynchronous export has returned.
            var deadline = DateTime.UtcNow.AddSeconds(timeoutSeconds);
            // overwrite=true may leave the previous export at this path until the new encode starts.
            // A stable old file must never be reported as this job's completed output.
            (long length, DateTime lastWriteUtc)? previousOutput = null;
            bool overwrite = RequestBool(job.Request, "overwrite");
            ExportDiscovery? discovery = null;
            string? startErrorCode = null;
            bool completionUnavailable = false;
            var start = Application.Current.Dispatcher.Invoke<(bool invoked, string method, string target, Task? task)?>(() =>
            {
                token.ThrowIfCancellationRequested();
                discovery = DiscoverExportSurface();
                if (job.ExportSource?.Matches(CaptureExportProject()) != true)
                {
                    startErrorCode = "EXPORT_PROJECT_CHANGED";
                    return null;
                }
                // A queued or resumed job may have missed the enqueue-time
                // check. Read the path before invoking the native exporter.
                startErrorCode = ExportInvocationPolicy.CaptureOutputBaseline(outputPath, overwrite, out previousOutput);
                if (startErrorCode != null)
                    return null;
                if (DateTime.UtcNow >= deadline)
                {
                    startErrorCode = "EXPORT_TIMEOUT";
                    return null;
                }
                var invocation = NativeExports.TryStart(() =>
                    StartNativeExport(discovery, outputPath, format, token, out completionUnavailable),
                    finished, token);
                if (invocation is null)
                    startErrorCode = NativeExports.CompletionUnknown
                        ? "EXPORT_COMPLETION_UNAVAILABLE" : "EXPORT_NATIVE_BUSY";
                return invocation;
            });
            if (start is null)
            {
                string message = startErrorCode switch
                {
                    "EXPORT_PROJECT_CHANGED" => "書き出し元のプロジェクトを確認できないため開始しませんでした",
                    "EXPORT_NATIVE_BUSY" => "前回のYMM4書き出しまたは出力検証が進行中です。完了後に再開してください",
                    "EXPORT_COMPLETION_UNAVAILABLE" => "前回のYMM4書き出しの終了を確認できません",
                    "EXPORT_TIMEOUT" => "制限時間内に書き出しを開始できませんでした",
                    _ => ExportDestinationFailureMessage(startErrorCode, outputPath)
                };
                UpdateJob(job, "failed", phase: startErrorCode == "EXPORT_TIMEOUT" ? "timeout" : "failed",
                    progress: 0, message: message, error: message,
                    errorCode: startErrorCode, result: new { output_path = outputPath, format });
                return;
            }
            var started = start.Value;
            if (!started.invoked)
            {
                bool dialogRequired = ExportInvocationPolicy.HasDialogOnlyMethod(
                    discovery!.Methods.Select(m => m.method), format);
                string code = completionUnavailable ? "EXPORT_COMPLETION_UNAVAILABLE" :
                    dialogRequired ? "EXPORT_DIALOG_REQUIRED" : "EXPORT_METHOD_UNAVAILABLE";
                string message = code switch
                {
                    "EXPORT_COMPLETION_UNAVAILABLE" => "このYMM4では完了を確認できる書き出し方法がありません",
                    "EXPORT_DIALOG_REQUIRED" => "保存先を指定できる書き出し方法がありません",
                    _ => "プログラムからの書き出し方法が見つかりません"
                };
                UpdateJob(job, "failed", phase: "failed", progress: 0, message: message, error: message,
                    errorCode: code,
                    result: new { discovered = discovery.Describe(), output_path = outputPath, format });
                return;
            }
            if (started.task == null)
            {
                const string message = "YMM4の書き出しを呼びましたが、完了を確認するタスクが返りませんでした";
                UpdateJob(job, "failed", phase: "failed", progress: 0, message: message, error: message,
                    errorCode: "EXPORT_COMPLETION_UNAVAILABLE",
                    result: new { output_path = outputPath, invoked = started.method, outcome_unknown = true });
                return;
            }
            UpdateJob(job, "running", phase: "render", progress: 15,
                message: "書き出しを開始しました: " + started.method,
                checkpoint: new { output_path = outputPath, method = started.method, target = started.target });

            var outcome = await ExportTaskDeadline.WaitForCompletion(started.task, deadline, token);
            if (outcome == ExportTaskOutcome.Failed)
            {
                const string message = "YMM4が書き出しの失敗を返しました";
                UpdateJob(job, "failed", phase: "failed", message: message, error: message,
                    errorCode: "EXPORT_NATIVE_FAILED",
                    result: new { output_path = outputPath, invoked = started.method });
                return;
            }
            if (outcome == ExportTaskOutcome.TimedOut)
            {
                UpdateJob(job, "failed", phase: "timeout",
                    message: "書き出し処理が制限時間内に完了しませんでした",
                    error: "timeout_seconds=" + timeoutSeconds, errorCode: "EXPORT_TIMEOUT",
                    result: new { output_path = outputPath, invoked = started.method });
                return;
            }

            var stability = new ExportOutputStability();
            bool outputWasRemoved = false;
            while (DateTime.UtcNow < deadline)
            {
                token.ThrowIfCancellationRequested();
                var observed = ExportInvocationPolicy.ReadOutputSnapshot(outputPath);
                if (observed == null) outputWasRemoved = true;
                var candidate = outputWasRemoved || observed != previousOutput ? observed : null;
                bool stable = stability.Observe(candidate);
                if (candidate is { } output)
                {
                    long size = output.length;
                    int progress = (int)Math.Clamp(20 + (DateTime.UtcNow - (deadline - TimeSpan.FromSeconds(timeoutSeconds))).TotalSeconds / timeoutSeconds * 70, 20, 90);
                    UpdateJob(job, "running", phase: "render", progress: progress,
                        message: "出力ファイルを検出: " + size + " bytes",
                        checkpoint: new { output_path = outputPath, bytes = size });
                    if (stable)
                    {
                        // Discard verification if the file changed while it was inspected.
                        if (!ExportTaskDeadline.TryInspectOutput(
                                () => (VerifyMediaFile(outputPath, format),
                                    ExportInvocationPolicy.ReadOutputSnapshot(outputPath)),
                                deadline, token, out var inspection))
                            break;
                        var (verify, afterVerification) = inspection;
                        if (afterVerification != candidate)
                        {
                            if (afterVerification == null) outputWasRemoved = true;
                            stability.Observe(null);
                        }
                        else if (!verify.ok)
                        {
                            UpdateJob(job, "failed", phase: "verify", progress: 95,
                                message: verify.error, error: verify.error, errorCode: verify.errorCode, result: verify.payload);
                            return;
                        }
                        else
                        {
                            UpdateJob(job, "completed", phase: "verify", progress: 100,
                                message: "書き出し完了", result: verify.payload);
                            return;
                        }
                    }
                }
                var remaining = deadline - DateTime.UtcNow;
                if (remaining <= TimeSpan.Zero) break;
                await Task.Delay(remaining < TimeSpan.FromSeconds(1) ? remaining : TimeSpan.FromSeconds(1), token);
            }
            UpdateJob(job, "failed", phase: "timeout",
                message: "書き出しが制限時間内に完了しませんでした",
                error: "timeout_seconds=" + timeoutSeconds, errorCode: "EXPORT_TIMEOUT",
                result: new { output_path = outputPath, invoked = started.method });
        }

        private async Task<object> OpenProject(HttpListenerRequest req, bool templateOpen = false)
        {
            var body = await ReadBody(req);
            string path = RequireAbsolutePath(body, "path");
            bool force = !templateOpen && GetBool(body, "force", false);
            string? expectedCurrent = null;
            TemplateFileState? expectedFile = null;
            if (templateOpen)
            {
                if (!body.TryGetValue("expected_current_project_path", out var expected) ||
                    (expected.ValueKind != JsonValueKind.Null && expected.ValueKind != JsonValueKind.String))
                    throw new ArgumentException("expected_current_project_path must be an absolute path or null");
                if (expected.ValueKind == JsonValueKind.String)
                    expectedCurrent = RequireAbsolutePath(body, "expected_current_project_path");
                if (body.TryGetValue("expected_template_file", out var state))
                    expectedFile = TemplateFileState.Parse(state);
            }
            if (!path.EndsWith(".ymmp", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("project path must end with .ymmp");
            if (expectedFile == null && !File.Exists(path))
                return Failure("FILE_NOT_FOUND", "プロジェクトファイルがありません: " + path);
            return await RunOnUi(async () =>
            {
                bool? isSaved = CurrentProjectSaveState();
                if (templateOpen)
                {
                    string? current = CurrentProjectPath();
                    bool sameProject = expectedCurrent == null ? current == null :
                        EditCheckpointSafety.SameProject(expectedCurrent, current);
                    if (isSaved is not true || !sameProject)
                        return Failure("TEMPLATE_CURRENT_PROJECT_CHANGED", "現在のプロジェクトが切り替わったか、保存状態を確認できません");
                    if (expectedFile is TemplateFileState file && !file.Matches(path))
                        return Failure("TEMPLATE_SOURCE_FILE_CHANGED", "テンプレートファイルが変更されたか、ファイルの状態を確認できません");
                }
                else if (!force)
                {
                    if (isSaved == false)
                        return Failure("UNSAVED_CHANGES", "現在のプロジェクトに未保存の変更があります。保存するか force=true を指定してください");
                    if (isSaved == null)
                        return Failure("PROJECT_SAVE_STATE_UNKNOWN", "保存状態を確認できません。現在のプロジェクトを確認してから force=true を指定してください");
                }
                var invoked = InvokeNamed(OpenMethodHints, path);
                if (!invoked.ok)
                    return Failure("OPEN_METHOD_UNAVAILABLE", "プロジェクトをパス指定で開く方法が見つかりません");
                if (!await ExportInvocationPolicy.WaitForProjectOperation(invoked.task))
                    return Failure("OPEN_PROJECT_FAILED", "YMM4がプロジェクトの読み込み失敗を返しました", true);
                if (!EditCheckpointSafety.SameProject(path, CurrentProjectPath()))
                    return Failure("OPEN_PROJECT_UNVERIFIED",
                        "指定されたプロジェクトが開かれたことを確認できません", true);
                return (object)new { success = true, action = "open", path, method = invoked.method, target = invoked.target };
            });
        }

        private async Task<object> SaveProjectAs(HttpListenerRequest req, bool templateCopy = false)
        {
            var body = await ReadBody(req);
            string path = RequireAbsolutePath(body, "path");
            if (!path.EndsWith(".ymmp", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("project path must end with .ymmp");
            bool overwrite = GetBool(body, "overwrite", false);
            string? expectedTemplate = templateCopy ? RequireAbsolutePath(body, "expected_template_path") : null;
            TemplateVideoSettings? expectedVideo = templateCopy &&
                body.TryGetValue("expected_template_video_settings", out var settings)
                ? TemplateVideoSettings.Parse(settings) : null;
            TemplateFileState? expectedFile = templateCopy &&
                body.TryGetValue("expected_template_file", out var state)
                ? TemplateFileState.Parse(state) : null;
            if (expectedTemplate != null && (overwrite ||
                    !expectedTemplate.EndsWith(".ymmp", StringComparison.OrdinalIgnoreCase) ||
                    EditCheckpointSafety.SameProject(expectedTemplate, path)))
                throw new ArgumentException("Template saves require a different .ymmp path without overwrite");
            if (!ProjectBackup.CanUseSaveDestination(path, overwrite))
                return Failure("FILE_EXISTS", "保存先に既存のファイルまたはフォルダがあります");
            var parent = Path.GetDirectoryName(path);
            if (string.IsNullOrEmpty(parent) || !Directory.Exists(parent))
                return Failure("DIRECTORY_NOT_FOUND", "保存先フォルダがありません: " + parent);
            var originalDestination = overwrite ? TemplateFileState.Read(path) : null;
            string? backupPath;
            try { backupPath = overwrite ? BackupProjectFile(path) : null; }
            catch (Exception ex) { return Failure("BACKUP_FAILED", "既存プロジェクトを退避できません: " + ex.Message); }
            bool saveAttempted = false;
            try
            {
                return await RunOnUi(SaveOnUi);
            }
            catch (Exception ex)
            {
                return ProjectSaveFailure("SAVE_AS_FAILED", ex.InnerException?.Message ?? ex.Message,
                    path, backupPath, outcomeUnknown: saveAttempted);
            }

            async Task<object> SaveOnUi()
            {
                // The caller's earlier GET cannot prevent the active project
                // changing before the save request reaches the dispatcher.
                if (expectedTemplate != null &&
                    !EditCheckpointSafety.IsStableSavedProject(expectedTemplate, CurrentProjectPath(),
                        CurrentProjectSaveState()))
                    return Failure("TEMPLATE_SOURCE_CHANGED", "テンプレートが切り替わったか、未保存の変更があります");
                if (expectedVideo is TemplateVideoSettings expected)
                {
                    var vm = GetMainViewModel();
                    if (vm == null || !expected.Matches(ReadProjectVideoInfo(vm)))
                        return Failure("TEMPLATE_SOURCE_SETTINGS_CHANGED",
                            "保存直前にテンプレートのFPSまたは解像度が変わったか、確認できません");
                }
                if (expectedTemplate != null && expectedFile is TemplateFileState file &&
                    !file.Matches(expectedTemplate))
                    return Failure("TEMPLATE_SOURCE_FILE_CHANGED",
                        "保存直前に元のテンプレートファイルが変更されたか、状態を確認できません");
                var destinationError = TemplateFileState.CheckSaveAsDestination(
                    path, parent, overwrite, originalDestination, backupPath, out var beforeSave);
                if (destinationError is { } rejected)
                    return ProjectSaveFailure(rejected.Code, rejected.Message, path, backupPath);
                saveAttempted = true;
                var invoked = InvokeNamed(SaveAsMethodHints, path);
                if (!invoked.ok)
                    return ProjectSaveFailure("SAVE_AS_METHOD_UNAVAILABLE",
                        "別名保存のパス指定メソッドが見つかりません", path, backupPath);
                if (!await ExportInvocationPolicy.WaitForProjectOperation(invoked.task))
                    return ProjectSaveFailure("SAVE_AS_FAILED",
                        "YMM4が別名保存の失敗を返しました", path, backupPath, outcomeUnknown: true);
                if (TemplateFileState.ReadChanged(path, beforeSave) is not TemplateFileState written)
                    return ProjectSaveFailure("SAVE_AS_UNVERIFIED",
                        "別名保存後のファイル作成または更新を確認できません。再実行せず保存先を確認してください",
                        path, backupPath, outcomeUnknown: true);
                return (object)new { success = true, action = "save-as", path, method = invoked.method,
                    target = invoked.target, backup_path = backupPath,
                    saved_file = new { bytes = written.Bytes, last_write_utc = written.LastWriteUtc.ToString("O") } };
            }
        }

        private async Task<object> SaveCurrentProject()
        {
            var target = Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                return (path: CurrentProjectPath(), timeline: GetSaveTimeline(vm), hasViewModel: vm != null);
            });
            if (!target.hasViewModel)
                return ProjectSaveFailure("NO_MAIN_VIEW_MODEL", "MainViewModel取得失敗", target.path, null);
            if (target.path is not string path)
                return ProjectSaveFailure("SAVE_PATH_REQUIRED",
                    "保存先が未指定です。別名保存でプロジェクトのパスを指定してください", null, null);
            var original = TemplateFileState.Read(path);
            string? backupPath;
            try { backupPath = BackupProjectFile(path); }
            catch (Exception ex) { return Failure("BACKUP_FAILED", "既存プロジェクトを退避できません: " + ex.Message); }
            return await RunOnUi(async () =>
            {
                var vm = GetMainViewModel();
                if (vm == null)
                    return ProjectSaveFailure("NO_MAIN_VIEW_MODEL", "MainViewModel取得失敗", target.path, backupPath);
                // Do not save a project that was selected or reopened while its
                // predecessor's file was being backed up off the dispatcher.
                if (!EditCheckpointSafety.IsSameSaveTarget(
                    target.path, target.timeline, CurrentProjectPath(), GetSaveTimeline(vm)))
                    return ProjectSaveFailure("SAVE_PROJECT_CHANGED",
                        "バックアップ中に保存対象のプロジェクトが切り替わったため、保存を中止しました",
                        target.path, backupPath);
                var beforeSave = TemplateFileState.Read(path);
                if (!TemplateFileState.CanOverwriteAfterBackup(original, beforeSave, backupPath) ||
                    (beforeSave == null && !ProjectBackup.IsNewSaveDestinationAvailable(path)))
                    return ProjectSaveFailure("SAVE_DESTINATION_CHANGED",
                        "バックアップ後の保存先ファイルを確認できないため、上書きせず停止しました",
                        path, backupPath);
                if (vm.GetType().GetProperty("SaveProjectCommand")?.GetValue(vm) is not ICommand command)
                    return ProjectSaveFailure("SAVE_COMMAND_UNAVAILABLE",
                        "SaveProjectCommand が見つかりません", target.path, backupPath);
                bool? wasSaved;
                try
                {
                    if (!command.CanExecute(null))
                        return ProjectSaveFailure("SAVE_COMMAND_UNAVAILABLE",
                            "保存コマンドを実行できません", target.path, backupPath);
                    wasSaved = CurrentProjectSaveState();
                    var executeAsync = ExportInvocationPolicy.FindAwaitableCommand(command);
                    if (executeAsync == null)
                    {
                        command.Execute(null);
                    }
                    else
                    {
                        var task = ExportInvocationPolicy.GetCompletionTask(
                            executeAsync.Invoke(command, new object?[] { null }));
                        if (task == null)
                            return ProjectSaveFailure("SAVE_UNVERIFIED",
                                "YMM4の保存完了を確認できません。再実行せず保存先を確認してください",
                                path, backupPath, outcomeUnknown: true);
                        if (!await ExportInvocationPolicy.WaitForProjectOperation(task))
                            return ProjectSaveFailure("SAVE_COMMAND_FAILED", "YMM4が保存の失敗を返しました",
                                path, backupPath, outcomeUnknown: true);
                    }
                }
                catch (Exception ex)
                {
                    return ProjectSaveFailure("SAVE_COMMAND_FAILED", ex.InnerException?.Message ?? ex.Message,
                        target.path, backupPath, outcomeUnknown: true);
                }
                const string unverified = "対象プロジェクトの保存を確認できません。再実行せず保存先を確認してください";
                try
                {
                    if (EditCheckpointSafety.IsSameSaveTarget(
                            path, target.timeline, CurrentProjectPath(), GetSaveTimeline(GetMainViewModel())) &&
                        TemplateFileState.VerifiesCurrentSave(path, beforeSave, wasSaved, CurrentProjectSaveState()))
                        return (object)new { success = true, action = "save", path, backup_path = backupPath };
                }
                catch (Exception ex)
                {
                    return ProjectSaveFailure("SAVE_UNVERIFIED", unverified + " " + (ex.InnerException?.Message ?? ex.Message),
                        path, backupPath, outcomeUnknown: true);
                }
                return ProjectSaveFailure("SAVE_UNVERIFIED", unverified, path, backupPath, outcomeUnknown: true);
            });
        }

        private static object ProjectSaveFailure(
            string code, string message, string? path, string? backupPath, bool outcomeUnknown = false)
            => new { success = false, error_code = code, error = message, retryable = false,
                outcome_unknown = outcomeUnknown, path, backup_path = backupPath };

        private static object? GetSaveTimeline(object? vm)
        {
            var timeline = vm == null ? null : GetPropObj(vm, "ActiveTimelineViewModel");
            return timeline == null ? null : GetTimelineModel(timeline) ?? timeline;
        }

        private static string? BackupProjectFile(string? path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return null;
            McpSettings.PrepareDirectory();
            return ProjectBackup.BeforeOverwrite(path, Path.Combine(McpSettings.DirectoryPath, "project-backups"));
        }

        private static (string path, string format, bool overwrite, int timeout, string? key) ParseExportRequest(
            Dictionary<string, JsonElement> body)
        {
            string path = body.ContainsKey("output_path") ? GetStr(body, "output_path", "") : GetStr(body, "path", "");
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path は書き出し先の絶対パスで指定してください");
            path = path.Trim();
            if (!Path.IsPathFullyQualified(path)) throw new ArgumentException("path must be an absolute file path");
            path = Path.GetFullPath(path);
            string ext = Path.GetExtension(path).TrimStart('.').ToLowerInvariant();
            string format = GetStr(body, "format", ext).Trim().TrimStart('.').ToLowerInvariant();
            if (!ExportFormats.Contains(format)) throw new ArgumentException("format must be one of: mp4, wav, avi, mov, mkv, webm");
            if (ext.Length > 0 && !ext.Equals(format, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("path extension must match format");
            bool overwrite = GetBool(body, "overwrite", false);
            int timeout = 1800;
            if (body.TryGetValue("timeout_seconds", out var timeoutEl))
            {
                if (timeoutEl.ValueKind != JsonValueKind.Number || !timeoutEl.TryGetInt32(out timeout))
                    throw new ArgumentException("timeout_seconds must be an integer in 1..7200");
            }
            if (timeout < 1 || timeout > 7200) throw new ArgumentException("timeout_seconds must be an integer in 1..7200");
            string key = GetStr(body, "idempotency_key", "");
            if (!ExportInvocationPolicy.IsValidIdempotencyKey(key))
                throw new ArgumentException("idempotency_key must be at most 128 characters, without surrounding whitespace or control characters");
            return (path, format, overwrite, timeout, key.Length == 0 ? null : key);
        }

        private static string RequireAbsolutePath(Dictionary<string, JsonElement> body, string key)
        {
            string path = GetStr(body, key, "");
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException(key + " は絶対パスで指定してください");
            path = path.Trim();
            if (!Path.IsPathFullyQualified(path)) throw new ArgumentException("path must be an absolute file path");
            return Path.GetFullPath(path);
        }

        private static object GetAudioQa(HttpListenerRequest req)
        {
            string path = req.QueryString["path"] ?? "";
            double seconds = 2;
            string? raw = req.QueryString["min_silence_seconds"];
            if (raw != null && !double.TryParse(raw, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out seconds))
                throw new ArgumentException("min_silence_seconds must be a number");
            return WavAudioInspector.Inspect(path, seconds);
        }

        private static object GetExportQa(HttpListenerRequest req)
        {
            string path = req.QueryString["path"] ?? "";
            if (string.IsNullOrWhiteSpace(path) || !Path.IsPathFullyQualified(path)
                || !path.EndsWith(".mp4", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("path must be an absolute .mp4 file path");
            path = Path.GetFullPath(path);
            double? expectedDuration = null;
            double tolerance = 1;
            double? expectedFps = null;
            double fpsTolerance = 0.1;
            int? width = null, height = null, audioRate = null, audioChannels = null;
            bool requireAudio = false;
            var culture = System.Globalization.CultureInfo.InvariantCulture;
            if (req.QueryString["expected_duration_seconds"] is string durationText)
            {
                if (!double.TryParse(durationText, System.Globalization.NumberStyles.Float, culture, out double value))
                    throw new ArgumentException("expected_duration_seconds must be a number");
                expectedDuration = value;
            }
            if (req.QueryString["duration_tolerance_seconds"] is string toleranceText &&
                !double.TryParse(toleranceText, System.Globalization.NumberStyles.Float, culture, out tolerance))
                throw new ArgumentException("duration_tolerance_seconds must be a number");
            if (req.QueryString["expected_width"] is string widthText)
            {
                if (!int.TryParse(widthText, out int value)) throw new ArgumentException("expected_width must be an integer");
                width = value;
            }
            if (req.QueryString["expected_height"] is string heightText)
            {
                if (!int.TryParse(heightText, out int value)) throw new ArgumentException("expected_height must be an integer");
                height = value;
            }
            if (req.QueryString["expected_audio_sample_rate"] is string audioRateText)
            {
                if (!int.TryParse(audioRateText, out int value)) throw new ArgumentException("expected_audio_sample_rate must be an integer");
                audioRate = value;
            }
            if (req.QueryString["expected_audio_channels"] is string channelsText)
            {
                if (!int.TryParse(channelsText, out int value)) throw new ArgumentException("expected_audio_channels must be an integer");
                audioChannels = value;
            }
            if (req.QueryString["require_audio"] is string audioText && !bool.TryParse(audioText, out requireAudio))
                throw new ArgumentException("require_audio must be boolean");
            if (req.QueryString["expected_fps"] is string fpsText)
            {
                if (!double.TryParse(fpsText, System.Globalization.NumberStyles.Float, culture, out double value))
                    throw new ArgumentException("expected_fps must be a number");
                expectedFps = value;
            }
            if (req.QueryString["fps_tolerance"] is string fpsToleranceText &&
                !double.TryParse(fpsToleranceText, System.Globalization.NumberStyles.Float, culture, out fpsTolerance))
                throw new ArgumentException("fps_tolerance must be a number");
            // Validate expectations before accessing the file.
            ExportAcceptance.Evaluate(path, new Mp4Inspection(false, ""), expectedDuration,
                tolerance, width, height, requireAudio, expectedFps, fpsTolerance, audioRate, audioChannels);
            return ExportAcceptance.Evaluate(path, Mp4FileInspector.Inspect(path), expectedDuration,
                tolerance, width, height, requireAudio, expectedFps, fpsTolerance, audioRate, audioChannels);
        }

        private static object GetMediaFileInfo(HttpListenerRequest req)
        {
            string path = req.QueryString["path"] ?? "";
            if (string.IsNullOrWhiteSpace(path) || !Path.IsPathFullyQualified(path))
                throw new ArgumentException("path must be an absolute file path");
            path = Path.GetFullPath(path);
            var file = new FileInfo(path);
            string extension = file.Extension.ToLowerInvariant();
            if (req.QueryString["check_save_destination"] == "true")
            {
                if (extension != ".ymmp")
                    throw new ArgumentException("save destination path must end with .ymmp");
                if (!ProjectBackup.IsNewSaveDestinationAvailable(path))
                    return Failure("SAVE_DESTINATION_UNAVAILABLE", "保存先が使用済みか、親フォルダを確認できません");
                return new { success = true, exists = false, path, extension, save_destination_available = true };
            }
            if (!file.Exists)
                return new { success = true, exists = false, path, extension };
            return new
            {
                success = true,
                exists = true,
                path,
                extension,
                bytes = file.Length,
                last_write_utc = file.LastWriteTimeUtc.ToString("O")
            };
        }

        private static object GetMediaAssets(HttpListenerRequest req)
        {
            string directory = req.QueryString["directory"] ?? "";
            if (!int.TryParse(req.QueryString["max_results"] ?? "100", out int maxResults))
                throw new ArgumentException("max_results must be an integer");
            bool ParseFlag(string name)
            {
                string? value = req.QueryString[name];
                if (value == null || value.Equals("false", StringComparison.OrdinalIgnoreCase)) return false;
                if (value.Equals("true", StringComparison.OrdinalIgnoreCase)) return true;
                throw new ArgumentException(name + " must be boolean");
            }
            try { return AssetScanner.Scan(directory, req.QueryString["query"], ParseFlag("recursive"),
                ParseFlag("hash"), maxResults); }
            catch (DirectoryNotFoundException) { return Failure("DIRECTORY_NOT_FOUND", "素材フォルダがありません: " + directory); }
        }

        private static bool GetBool(Dictionary<string, JsonElement> body, string key, bool defaultValue)
        {
            if (!body.TryGetValue(key, out var value)) return defaultValue;
            if (value.ValueKind == JsonValueKind.True) return true;
            if (value.ValueKind == JsonValueKind.False) return false;
            throw new ArgumentException(key + " must be boolean");
        }

        private static string RequestString(Dictionary<string, object?> request, string key)
        {
            if (!request.TryGetValue(key, out var raw) || raw == null) return "";
            if (raw is JsonElement je)
                return je.ValueKind == JsonValueKind.String ? je.GetString() ?? "" : je.ToString();
            return raw.ToString() ?? "";
        }

        private static int RequestInt(Dictionary<string, object?> request, string key, int fallback)
        {
            if (!request.TryGetValue(key, out var raw) || raw == null) return fallback;
            if (raw is int i) return i;
            if (raw is long l && l >= int.MinValue && l <= int.MaxValue) return (int)l;
            if (raw is JsonElement je && je.ValueKind == JsonValueKind.Number && je.TryGetInt32(out var n)) return n;
            if (raw is string s && int.TryParse(s, out var parsed)) return parsed;
            return fallback;
        }

        private static bool RequestBool(Dictionary<string, object?> request, string key)
        {
            if (!request.TryGetValue(key, out var raw) || raw == null) return false;
            if (raw is bool value) return value;
            return raw is JsonElement element && element.ValueKind == JsonValueKind.True;
        }

        private static bool SameJobRequest(McpJob existing, string kind, Dictionary<string, object?> request,
            ExportProjectIdentity source)
            => existing.Kind == kind
               && existing.ExportSource?.Matches(source) == true
               && StringComparer.OrdinalIgnoreCase.Equals(RequestString(existing.Request, "output_path"), RequestString(request, "output_path"))
               && StringComparer.OrdinalIgnoreCase.Equals(RequestString(existing.Request, "format"), RequestString(request, "format"))
               && RequestBool(existing.Request, "overwrite") == RequestBool(request, "overwrite")
               && RequestInt(existing.Request, "timeout_seconds", 1800) == RequestInt(request, "timeout_seconds", 1800);

        private ExportDiscovery DiscoverExportSurface()
        {
            var found = new ExportDiscovery();
            var vm = GetMainViewModel();
            if (vm == null) return found;
            foreach (var name in new[] { "Main", "Project", "Player", "Preview", "ActiveTimeline" })
            {
                var obj = ResolveTarget(name);
                if (obj == null) continue;
                CollectSurface(obj, name, found);
            }
            var areas = GetPropEnum(vm, "AnchorableAreaViewModels");
            if (areas != null)
            {
                foreach (var area in areas)
                {
                    var inner = GetPropObj(area, "ViewModel") ?? area;
                    var typeName = inner.GetType().Name;
                    if (typeName.Contains("Output", StringComparison.OrdinalIgnoreCase)
                        || typeName.Contains("Export", StringComparison.OrdinalIgnoreCase)
                        || typeName.Contains("Render", StringComparison.OrdinalIgnoreCase))
                        CollectSurface(inner, typeName, found);
                }
            }
            foreach (Window window in Application.Current.Windows)
            {
                if (window.DataContext == null) continue;
                var typeName = window.DataContext.GetType().Name;
                if (typeName.Contains("Output", StringComparison.OrdinalIgnoreCase)
                    || typeName.Contains("Export", StringComparison.OrdinalIgnoreCase))
                    CollectSurface(window.DataContext, typeName, found);
            }
            return found;
        }

        private static void CollectSurface(object obj, string target, ExportDiscovery found)
        {
            var type = obj.GetType();
            foreach (var prop in type.GetProperties(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance))
            {
                if (typeof(ICommand).IsAssignableFrom(prop.PropertyType)
                    && (prop.Name.Contains("Output", StringComparison.OrdinalIgnoreCase)
                        || prop.Name.Contains("Export", StringComparison.OrdinalIgnoreCase)
                        || prop.Name.Contains("Render", StringComparison.OrdinalIgnoreCase)))
                    found.Commands.Add((target, prop.Name, obj));
                if (PathPropertyHints.Contains(prop.Name) && (prop.PropertyType == typeof(string) || Nullable.GetUnderlyingType(prop.PropertyType) == typeof(string)))
                    found.PathProperties.Add((target, prop.Name, obj));
            }
            foreach (var method in type.GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance))
            {
                if (method.IsSpecialName) continue;
                if (ExportMethodHints.Any(h => method.Name.Equals(h, StringComparison.OrdinalIgnoreCase)
                    || method.Name.Contains("Output", StringComparison.OrdinalIgnoreCase)
                    || method.Name.Contains("Export", StringComparison.OrdinalIgnoreCase)))
                {
                    if (method.Name.Contains("CommandList", StringComparison.OrdinalIgnoreCase)) continue;
                    found.Methods.Add((target, method, obj));
                }
            }
        }

        private static (bool invoked, string method, string target, Task? task) StartNativeExport(
            ExportDiscovery discovery, string outputPath, string format, CancellationToken token,
            out bool completionUnavailable)
        {
            completionUnavailable = false;
            foreach (var (target, method, obj) in discovery.Methods)
            {
                if (!ExportInvocationPolicy.AcceptsPath(method, format)) continue;
                if (!ExportInvocationPolicy.ReturnsCompletionTask(method))
                {
                    completionUnavailable = true;
                    continue;
                }
                object[] args = method.GetParameters().Length == 1
                    ? new object[] { outputPath } : new object[] { outputPath, format };
                // A thrown host call may have already started work. Do not
                // also invoke a fallback exporter for this job.
                token.ThrowIfCancellationRequested();
                var result = method.Invoke(obj, args);
                return (true, method.Name, target, ExportInvocationPolicy.GetCompletionTask(result));
            }

            foreach (var (target, name, obj) in discovery.Commands)
            {
                if (!ExportInvocationPolicy.MatchesFormat(name, format)
                    || GetPropObj(obj, name) is not ICommand command)
                    continue;
                var execute = ExportInvocationPolicy.FindAwaitableCommand(command);
                if (execute == null)
                {
                    completionUnavailable = true;
                    continue;
                }
                try
                {
                    if (!command.CanExecute(outputPath)) continue;
                }
                catch (Exception ex) when (ex is ArgumentException or InvalidCastException)
                {
                    continue;
                }
                token.ThrowIfCancellationRequested();
                var result = execute.Invoke(command, new object[] { outputPath });
                return (true, name, target, ExportInvocationPolicy.GetCompletionTask(result));
            }
            return (false, "", "", null);
        }

        private (bool ok, string method, string target, Task? task) InvokeNamed(string[] names, string path)
        {
            foreach (var targetName in new[] { "Main", "Project" })
            {
                var obj = ResolveTarget(targetName);
                if (obj == null) continue;
                var model = targetName == "Main" ? GetMainModel(obj) : null;
                foreach (var host in new object?[] { obj, model })
                {
                    if (host == null) continue;
                    foreach (var name in names)
                    {
                        var method = host.GetType().GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)
                            .FirstOrDefault(m => m.Name.Equals(name, StringComparison.OrdinalIgnoreCase)
                                && m.GetParameters().Length == 1
                                && m.GetParameters()[0].ParameterType == typeof(string));
                        if (method == null) continue;
                        return (true, method.Name, targetName,
                            ExportInvocationPolicy.InvokeProjectOperation(method, host, path));
                    }
                    foreach (var name in names.Select(n => n.EndsWith("Command", StringComparison.Ordinal) ? n : n + "Command"))
                    {
                        var prop = host.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance);
                        if (prop?.GetValue(host) is not ICommand cmd) continue;
                        object? param = cmd.CanExecute(path) ? path : null;
                        if (!cmd.CanExecute(param)) continue;
                        if (param == null) continue;
                        var executeAsync = ExportInvocationPolicy.FindAwaitableCommand(cmd);
                        if (executeAsync != null)
                            return (true, name, targetName,
                                ExportInvocationPolicy.InvokeProjectPathMethod(executeAsync, cmd, path));
                        cmd.Execute(param);
                        return (true, name, targetName, null);
                    }
                }
            }
            return (false, "", "", null);
        }

        private static (bool ok, string errorCode, string error, object payload) VerifyMediaFile(string path, string format)
        {
            if (!File.Exists(path))
                return (false, "EXPORT_FILE_MISSING", "出力ファイルがありません", new { output_path = path, format });
            var info = new FileInfo(path);
            if (info.Length < 32)
                return (false, "EXPORT_FILE_EMPTY", "出力ファイルが小さすぎます", new { output_path = path, bytes = info.Length, format });
            if (format.Equals("wav", StringComparison.OrdinalIgnoreCase))
            {
                if (WavAudioInspector.GetContainerError(path) is string error)
                    return (false, "EXPORT_VERIFY_FAILED", error,
                        new { output_path = path, bytes = info.Length, format });
                return (true, "", "", new { output_path = path, bytes = info.Length, format = "wav", has_audio = true, verified = true });
            }
            if (format.Equals("mp4", StringComparison.OrdinalIgnoreCase))
            {
                var inspected = Mp4FileInspector.Inspect(path);
                if (!inspected.Verified)
                    return (false, "EXPORT_VERIFY_FAILED", inspected.Error,
                        new { output_path = path, bytes = info.Length, format });
                return (true, "", "", new { output_path = path, bytes = info.Length, format = "mp4",
                    has_video = true, has_audio = inspected.HasAudio, brand = inspected.Brand,
                    duration_seconds = inspected.DurationSeconds, width = inspected.Width, height = inspected.Height,
                    average_fps = inspected.AverageFps, audio_sample_rate = inspected.AudioSampleRate,
                    audio_channels = inspected.AudioChannels,
                    verified = true });
            }
            if (!ExportContainerInspector.Matches(path, format))
                return (false, "EXPORT_VERIFY_FAILED", "出力ファイルのコンテナ構造が指定形式と一致しません",
                    new { output_path = path, bytes = info.Length, format, verified = false });
            return (true, "", "", new { output_path = path, bytes = info.Length, format, verified = true,
                verification_scope = "container_structure_only", streams_verified = false });
        }

        private sealed class ExportDiscovery
        {
            public List<(string target, string name, object obj)> Commands { get; } = new();
            public List<(string target, MethodInfo method, object obj)> Methods { get; } = new();
            public List<(string target, string name, object obj)> PathProperties { get; } = new();

            public object Describe() => new
            {
                commands = Commands.Select(c => c.target + "." + c.name).Distinct().ToArray(),
                methods = Methods.Select(m => m.target + "." + m.method.Name + "(" +
                    string.Join(",", m.method.GetParameters().Select(p => p.ParameterType.Name)) + ")").Distinct().ToArray(),
                path_properties = PathProperties.Select(p => p.target + "." + p.name).Distinct().ToArray()
            };
        }
    }
}
