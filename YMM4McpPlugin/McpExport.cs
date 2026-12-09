using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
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

        private async Task<object> EnqueueExport(HttpListenerRequest req)
        {
            var body = await ReadBody(req);
            var parsed = ParseExportRequest(body);
            var request = new Dictionary<string, object?>
            {
                ["output_path"] = parsed.path,
                ["format"] = parsed.format,
                ["overwrite"] = parsed.overwrite,
                ["timeout_seconds"] = parsed.timeout
            };
            var existing = FindIdempotentJob(parsed.key);
            if (existing != null)
                return SameJobRequest(existing, "export", request)
                    ? DescribeJob(existing)
                    : Failure("IDEMPOTENCY_KEY_CONFLICT", "idempotency_key は別の書き出し要求に使用されています");
            if (File.Exists(parsed.path) && !parsed.overwrite)
                return Failure("FILE_EXISTS", "出力先が既に存在します。overwrite=true で上書きしてください");
            var parent = Path.GetDirectoryName(parsed.path);
            if (string.IsNullOrEmpty(parent) || !Directory.Exists(parent))
                return Failure("DIRECTORY_NOT_FOUND", "出力先フォルダがありません: " + parent);

            var job = CreateJob("export", request, parsed.key, out bool created, out bool conflict);
            if (conflict)
                return Failure("IDEMPOTENCY_KEY_CONFLICT", "idempotency_key は別の書き出し要求に使用されています");
            if (created)
                RunJob(job, (running, token) => ExecuteExportJob(running, parsed.path, parsed.format, parsed.timeout, token));
            return DescribeJob(job);
        }

        private object RestartExport(McpJob previous)
        {
            string path = RequestString(previous.Request, "output_path");
            string format = RequestString(previous.Request, "format");
            if (string.IsNullOrEmpty(format)) format = "mp4";
            int timeout = RequestInt(previous.Request, "timeout_seconds", 1800);
            if (string.IsNullOrEmpty(path))
                return Failure("JOB_NOT_RESUMABLE", "元の出力パスが残っていません");
            var request = new Dictionary<string, object?>(previous.Request);
            // The predecessor ID makes repeated resume calls idempotent even when the
            // original request had no key. A failed successor can itself be resumed.
            var job = CreateJob("export", request, previous.Id + ":resume",
                out bool created, out bool conflict);
            if (conflict)
                return Failure("IDEMPOTENCY_KEY_CONFLICT", "再開キーは別の書き出し要求に使用されています");
            if (created)
                RunJob(job, (running, token) => ExecuteExportJob(running, path, format, timeout, token));
            return DescribeJob(job);
        }

        private async Task ExecuteExportJob(McpJob job, string outputPath, string format, int timeoutSeconds, CancellationToken token)
        {
            UpdateJob(job, "running", phase: "prepare", progress: 5, message: "出力パイプラインを探索中",
                checkpoint: new { output_path = outputPath, format });
            // The timeout covers native invocation AND file verification, not just
            // the period after a native asynchronous export has returned.
            var deadline = DateTime.UtcNow.AddSeconds(timeoutSeconds);
            // overwrite=true may leave the previous export at this path until the new encode starts.
            // A stable old file must never be reported as this job's completed output.
            (long length, DateTime lastWriteUtc)? previousOutput = null;
            if (File.Exists(outputPath))
            {
                var oldFile = new FileInfo(outputPath);
                previousOutput = (oldFile.Length, oldFile.LastWriteTimeUtc);
            }
            var discovery = Application.Current.Dispatcher.Invoke(() => DiscoverExportSurface());
            var started = Application.Current.Dispatcher.Invoke(() => StartNativeExport(discovery, outputPath, format));
            if (!started.invoked)
            {
                bool dialogRequired = ExportInvocationPolicy.HasDialogOnlyMethod(
                    discovery.Methods.Select(m => m.method), format);
                UpdateJob(job, "failed", phase: "failed", progress: 0,
                    message: dialogRequired ? "保存先を指定できる書き出し方法がありません" : "プログラムからの書き出し方法が見つかりません",
                    error: dialogRequired ? "YMM4の出力ダイアログはMCPから自動入力できません" : "YMM4の出力コマンド/メソッドを実行できませんでした",
                    errorCode: dialogRequired ? "EXPORT_DIALOG_REQUIRED" : "EXPORT_METHOD_UNAVAILABLE",
                    result: new { discovered = discovery.Describe(), output_path = outputPath, format });
                return;
            }
            UpdateJob(job, "running", phase: "render", progress: 15,
                message: "書き出しを開始しました: " + started.method,
                checkpoint: new { output_path = outputPath, method = started.method, target = started.target });

            if (started.task != null &&
                !await ExportTaskDeadline.WaitForCompletion(started.task, deadline, token))
            {
                UpdateJob(job, "failed", phase: "timeout",
                    message: "書き出し処理が制限時間内に完了しませんでした",
                    error: "timeout_seconds=" + timeoutSeconds, errorCode: "EXPORT_TIMEOUT",
                    result: new { output_path = outputPath, invoked = started.method });
                return;
            }

            long lastSize = -1;
            int stable = 0;
            bool outputWasRemoved = false;
            while (DateTime.UtcNow < deadline)
            {
                token.ThrowIfCancellationRequested();
                var outputInfo = File.Exists(outputPath) ? new FileInfo(outputPath) : null;
                if (outputInfo == null) outputWasRemoved = true;
                if (outputInfo != null && (previousOutput == null || outputWasRemoved ||
                    outputInfo.Length != previousOutput.Value.length ||
                    outputInfo.LastWriteTimeUtc != previousOutput.Value.lastWriteUtc))
                {
                    long size = outputInfo.Length;
                    if (size > 0 && size == lastSize) stable++;
                    else stable = 0;
                    lastSize = size;
                    int progress = (int)Math.Clamp(20 + (DateTime.UtcNow - (deadline - TimeSpan.FromSeconds(timeoutSeconds))).TotalSeconds / timeoutSeconds * 70, 20, 90);
                    UpdateJob(job, "running", phase: "render", progress: progress,
                        message: "出力ファイルを検出: " + size + " bytes",
                        checkpoint: new { output_path = outputPath, bytes = size });
                    if (stable >= 3 && size >= 32)
                    {
                        var verify = VerifyMediaFile(outputPath, format);
                        if (!verify.ok)
                        {
                            UpdateJob(job, "failed", phase: "verify", progress: 95,
                                message: verify.error, error: verify.error, errorCode: verify.errorCode, result: verify.payload);
                            return;
                        }
                        UpdateJob(job, "completed", phase: "verify", progress: 100,
                            message: "書き出し完了", result: verify.payload);
                        return;
                    }
                }
                else
                {
                    stable = 0;
                    lastSize = -1;
                }
                await Task.Delay(1000, token);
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
                if (invoked.task != null) await invoked.task;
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
            string? backupPath;
            try { backupPath = overwrite ? BackupProjectFile(path) : null; }
            catch (Exception ex) { return Failure("BACKUP_FAILED", "既存プロジェクトを退避できません: " + ex.Message); }
            return await RunOnUi(async () =>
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
                // The destination or its parent may have changed while the UI was busy.
                if (!Directory.Exists(parent))
                    return Failure("DIRECTORY_NOT_FOUND", "保存先フォルダがありません: " + parent);
                if (!ProjectBackup.CanUseSaveDestination(path, overwrite))
                    return Failure("FILE_EXISTS", "保存先に既存のファイルまたはフォルダがあります");
                if (templateCopy && !ProjectBackup.IsNewSaveDestinationAvailable(path))
                    return Failure("SAVE_DESTINATION_UNAVAILABLE", "保存先に新しいテンプレートを作成できることを確認できません");
                var invoked = InvokeNamed(SaveAsMethodHints, path);
                if (!invoked.ok)
                    return (object)new { success = false, error_code = "SAVE_AS_METHOD_UNAVAILABLE",
                        error = "別名保存のパス指定メソッドが見つかりません", retryable = false,
                        outcome_unknown = false, backup_path = backupPath };
                if (invoked.task != null) await invoked.task;
                return (object)new { success = true, action = "save-as", path, method = invoked.method,
                    target = invoked.target, backup_path = backupPath,
                    saved_file = templateCopy ? ReadTemplateSaveMetadata(path) : null };
            });
        }

        private static object ReadTemplateSaveMetadata(string path)
        {
            if (TemplateFileState.Read(path) is not TemplateFileState written)
                throw new IOException("保存直後のテンプレートのファイル情報を確認できません");

            return new { bytes = written.Bytes, last_write_utc = written.LastWriteUtc.ToString("O") };
        }

        private object SaveCurrentProject()
        {
            string? backupPath;
            try { backupPath = BackupProjectFile(CurrentProjectPath()); }
            catch (Exception ex) { return Failure("BACKUP_FAILED", "既存プロジェクトを退避できません: " + ex.Message); }
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                if (vm == null) return Failure("NO_MAIN_VIEW_MODEL", "MainViewModel取得失敗");
                if (vm.GetType().GetProperty("SaveProjectCommand")?.GetValue(vm) is not ICommand command)
                    return (object)new { success = false, error_code = "SAVE_COMMAND_UNAVAILABLE",
                        error = "SaveProjectCommand が見つかりません", retryable = false,
                        outcome_unknown = false, backup_path = backupPath };
                try
                {
                    if (!command.CanExecute(null)) return Failure("SAVE_COMMAND_UNAVAILABLE", "保存コマンドを実行できません");
                    command.Execute(null);
                }
                catch (Exception ex) { return Failure("SAVE_COMMAND_FAILED", ex.InnerException?.Message ?? ex.Message, true); }
                return (object)new { success = true, action = "save", backup_path = backupPath };
            });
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

        private static bool SameJobRequest(McpJob existing, string kind, Dictionary<string, object?> request)
            => existing.Kind == kind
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
            ExportDiscovery discovery, string outputPath, string format)
        {
            foreach (var (target, method, obj) in discovery.Methods)
            {
                if (!ExportInvocationPolicy.AcceptsPath(method, format)) continue;
                var parameters = method.GetParameters();
                object?[] args;
                if (parameters.Length == 1)
                    args = new object?[] { outputPath };
                else if (parameters.Length == 2)
                    args = new object?[] { outputPath, format };
                else continue;
                try
                {
                    var result = method.Invoke(obj, args);
                    Task? task = result as Task;
                    return (true, method.Name, target, task);
                }
                catch { }
            }

            foreach (var (target, name, obj) in discovery.Commands)
            {
                try
                {
                    var prop = obj.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance);
                    if (prop?.GetValue(obj) is not ICommand cmd) continue;
                    if (!ExportInvocationPolicy.MatchesFormat(name, format) || !cmd.CanExecute(outputPath)) continue;
                    cmd.Execute(outputPath);
                    return (true, name, target, null);
                }
                catch { }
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
                        var result = method.Invoke(host, new object[] { path });
                        return (true, method.Name, targetName, result as Task);
                    }
                    foreach (var name in names.Select(n => n.EndsWith("Command", StringComparison.Ordinal) ? n : n + "Command"))
                    {
                        var prop = host.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance);
                        if (prop?.GetValue(host) is not ICommand cmd) continue;
                        object? param = cmd.CanExecute(path) ? path : null;
                        if (!cmd.CanExecute(param)) continue;
                        if (param == null) continue;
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
            Span<byte> header = stackalloc byte[12];
            using (var fs = File.OpenRead(path))
            {
                int read = fs.Read(header);
                if (read < 12)
                    return (false, "EXPORT_FILE_EMPTY", "出力ファイルが小さすぎます", new { output_path = path, bytes = info.Length, format });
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
            if (format.Equals("wav", StringComparison.OrdinalIgnoreCase))
            {
                bool riff = header[0] == (byte)'R' && header[1] == (byte)'I' && header[2] == (byte)'F' && header[3] == (byte)'F';
                bool wave = header[8] == (byte)'W' && header[9] == (byte)'A' && header[10] == (byte)'V' && header[11] == (byte)'E';
                if (!riff || !wave)
                    return (false, "EXPORT_VERIFY_FAILED", "WAVヘッダが不正です",
                        new { output_path = path, bytes = info.Length, format });
                return (true, "", "", new { output_path = path, bytes = info.Length, format = "wav", has_audio = true, verified = true });
            }
            return (true, "", "", new { output_path = path, bytes = info.Length, format, verified = true });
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
