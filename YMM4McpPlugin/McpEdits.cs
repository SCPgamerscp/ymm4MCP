using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;

namespace YMM4McpPlugin
{
    public partial class McpHttpServer
    {
        private static readonly JsonSerializerOptions EditJson = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            WriteIndented = true
        };
        private static readonly Regex CheckpointIdPattern = new("^cp_[A-Za-z0-9]{8,64}$", RegexOptions.Compiled);
        private readonly object _editsLock = new();
        private List<EditBindingRecord> _editBindings = new();
        private List<CheckpointRecord> _checkpoints = new();

        private static string EditsFilePath => Path.Combine(McpSettings.DirectoryPath, "edits.json");
        private static string CheckpointsFilePath => Path.Combine(McpSettings.DirectoryPath, "checkpoints.json");
        private static string CheckpointBackupDir => Path.Combine(McpSettings.DirectoryPath, "checkpoints");

        private async Task<object?> TryRouteEdits(HttpListenerRequest req, string path)
        {
            if (!path.StartsWith("/api/edits", StringComparison.OrdinalIgnoreCase))
                return null;
            var rest = path.Equals("/api/edits", StringComparison.OrdinalIgnoreCase)
                       || path.Equals("/api/edits/", StringComparison.OrdinalIgnoreCase)
                ? ""
                : path[10..].Trim('/');
            if (rest.Length == 0 || rest.Equals("state", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod != "GET") throw new ArgumentException("Unsupported edits method");
                return GetEditState();
            }
            if (rest.Equals("bindings", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod == "GET") return ListEditBindings(req);
                if (req.HttpMethod == "POST") return await SaveEditBindings(req);
                throw new ArgumentException("Unsupported bindings method");
            }
            if (rest.Equals("checkpoint", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod != "POST") throw new ArgumentException("Unsupported checkpoint method");
                return await CreateCheckpoint(req);
            }
            if (rest.Equals("checkpoints", StringComparison.OrdinalIgnoreCase)
                || rest.Equals("checkpoints/", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod != "GET") throw new ArgumentException("Unsupported checkpoints method");
                return ListCheckpoints();
            }
            if (rest.StartsWith("checkpoints/", StringComparison.OrdinalIgnoreCase))
            {
                string id = rest[12..].Trim('/');
                if (!CheckpointIdPattern.IsMatch(id)) throw new ArgumentException("checkpoint id is invalid");
                if (req.HttpMethod != "GET") throw new ArgumentException("Unsupported checkpoint method");
                return GetCheckpoint(id);
            }
            if (rest.Equals("restore-backup", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod != "POST") throw new ArgumentException("Unsupported restore-backup method");
                return await RollbackCheckpoint(req, restoreOnly: true);
            }
            if (rest.Equals("rollback", StringComparison.OrdinalIgnoreCase))
            {
                if (req.HttpMethod != "POST") throw new ArgumentException("Unsupported rollback method");
                return await RollbackCheckpoint(req);
            }
            return Failure("NOT_FOUND", "Unknown edits path");
        }

        private object GetEditState()
        {
            var items = SnapshotTimelineItems();
            if (items == null) return Failure("ITEMS_UNAVAILABLE", "タイムライン項目を取得できません");
            return new
            {
                success = true,
                scenes = new[]
                {
                    new { id = "timeline", duration_policy = "fit_content", items }
                },
                item_count = items.Count,
                bindings = SnapshotBindings().Select(DescribeBinding).ToArray(),
                checkpoints = SnapshotCheckpoints().Select(DescribeCheckpoint).ToArray(),
                note = "Host timeline has no scene labels; items are returned as one scene."
            };
        }

        private List<object>? SnapshotTimelineItems()
        {
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                if (vm == null) return null;
                var tvm = GetPropObj(vm, "ActiveTimelineViewModel");
                if (tvm == null) return null;
                var rawItems = GetPropEnum(tvm, "Items");
                if (rawItems == null) return null;
                var items = new List<object>();
                foreach (var iv in rawItems)
                {
                    var info = ReadItemInfo(iv);
                    var identity = GetItemIdentity(info.item);
                    items.Add(new
                    {
                        item_id = identity.id,
                        revision = GetItemRevision(info.item),
                        identity_persistent = identity.persistent,
                        layer = info.layer,
                        frame = info.frame,
                        length = info.length,
                        endFrame = (long)info.frame + info.length,
                        type = info.type,
                        text = info.text,
                        source = GetPropObj(info.item, "FilePath")?.ToString(),
                    });
                }
                return items;
            });
        }

        private List<string>? SnapshotItemIds()
            => SnapshotItemValues(item => GetItemIdentity(item).id);

        private List<T>? SnapshotItemValues<T>(Func<object, T> read)
        {
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                if (vm == null) return null;
                var tvm = GetPropObj(vm, "ActiveTimelineViewModel");
                if (tvm == null) return null;
                var rawItems = GetPropEnum(tvm, "Items");
                if (rawItems == null) return null;
                var values = new List<T>();
                // Preserve every row so callers can detect missing or ambiguous identities.
                foreach (var iv in rawItems)
                    values.Add(read(ReadItemInfo(iv).item));
                return values;
            });
        }

        private object ListEditBindings(HttpListenerRequest req)
        {
            string key = req.QueryString["idempotency_key"] ?? req.QueryString["key"] ?? "";
            lock (_editsLock)
            {
                var records = string.IsNullOrEmpty(key)
                    ? _editBindings
                    : _editBindings.Where(b => b.IdempotencyKey == key).ToList();
                return new { success = true, bindings = records.Select(DescribeBinding).ToArray() };
            }
        }

        private async Task<object> SaveEditBindings(HttpListenerRequest req)
        {
            var body = await ReadBody(req);
            string key = GetStr(body, "idempotency_key", "");
            if (key.Length is < 1 or > 128 || key.Trim() != key)
                throw new ArgumentException("idempotency_key must be a 1..128 character string");
            string hash = GetStr(body, "plan_hash", "");
            if (hash.Length is < 16 or > 128)
                throw new ArgumentException("plan_hash is required");
            if (!body.TryGetValue("items", out var itemsEl) || itemsEl.ValueKind != JsonValueKind.Array)
                throw new ArgumentException("items must be an array");
            var items = new List<EditBoundItem>();
            var seenLogicalIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (var el in itemsEl.EnumerateArray())
            {
                if (items.Count >= EditCheckpointSafety.MaxBindings)
                    throw new ArgumentException("too many binding items");
                if (el.ValueKind != JsonValueKind.Object) throw new ArgumentException("binding items must be objects");
                string id = el.TryGetProperty("id", out var idEl) && idEl.ValueKind == JsonValueKind.String ? idEl.GetString() ?? "" : "";
                string itemId = el.TryGetProperty("item_id", out var itemEl) && itemEl.ValueKind == JsonValueKind.String ? itemEl.GetString() ?? "" : "";
                EditCheckpointSafety.ValidateBinding(id, itemId, seenLogicalIds);
                string? revision = null;
                if (el.TryGetProperty("revision", out var revEl) && revEl.ValueKind != JsonValueKind.Null)
                {
                    if (revEl.ValueKind != JsonValueKind.String)
                        throw new ArgumentException("binding revision must be a string when supplied");
                    revision = revEl.GetString();
                }
                items.Add(new EditBoundItem { Id = id, ItemId = itemId, Revision = revision });
            }
            var record = new EditBindingRecord
            {
                IdempotencyKey = key,
                PlanHash = hash,
                UpdatedAt = DateTime.UtcNow.ToString("o"),
                Items = items
            };
            // Read each native ID and revision from the same live item. A revision
            // may have changed since the client verified the EditPlan's result.
            var liveItems = SnapshotItemValues(item => (GetItemIdentity(item).id, GetItemRevision(item)));
            lock (_editsLock)
            {
                var existing = _editBindings.FirstOrDefault(b => b.IdempotencyKey == key);
                // Validate the first save as well as subsequent reconciliation.
                // Otherwise a new idempotency key could persist nonexistent item IDs.
                if (existing == null &&
                    !EditCheckpointSafety.CompatibleBindingUpdate(
                        Array.Empty<(string Id, string ItemId, string? Revision)>(),
                        items.Select(i => (i.Id, i.ItemId, i.Revision)), liveItems))
                    return Failure("BINDINGS_INVALID", "EditPlanバインディングが現在のタイムラインと一致しません");
                if (existing != null &&
                    (!string.Equals(existing.PlanHash, hash, StringComparison.Ordinal) ||
                     existing.Items == null ||
                     !EditCheckpointSafety.CompatibleBindingUpdate(
                         existing.Items.Select(i => (i.Id, i.ItemId, i.Revision)),
                         items.Select(i => (i.Id, i.ItemId, i.Revision)), liveItems)))
                    return Failure("IDEMPOTENCY_KEY_CONFLICT", "idempotency_key is already bound to conflicting EditPlan items");
                var updated = _editBindings.Where(b => b.IdempotencyKey != key).Select(b => b.Clone()).ToList();
                updated.Add(record);
                if (updated.Count > 40)
                    updated = updated.TakeLast(30).ToList();
                try
                {
                    PersistEditBindings(updated);
                    _editBindings = updated;
                }
                catch (Exception ex)
                {
                    Log("EditPlanバインディング保存に失敗: " + ex.Message);
                    return Failure("BINDINGS_NOT_SAVED", "EditPlanバインディングを保存できませんでした");
                }
            }
            return new { success = true, idempotency_key = key, item_count = items.Count, plan_hash = hash };
        }

        private List<EditBindingRecord> SnapshotBindings()
        {
            lock (_editsLock)
                return _editBindings.Select(b => b.Clone()).ToList();
        }

        private void RestoreEditBindings()
        {
            try
            {
                if (!File.Exists(EditsFilePath)) return;
                var records = JsonSerializer.Deserialize<List<EditBindingRecord>>(File.ReadAllText(EditsFilePath), EditJson);
                if (records == null) return;
                // The file may have been manually edited, truncated or left by an
                // older version. Reject ambiguous keys and invalid item bindings
                // before they can influence a later idempotent EditPlan replay.
                var duplicateKeys = records.Where(r => r != null
                        && !string.IsNullOrEmpty(r.IdempotencyKey))
                    .GroupBy(r => r.IdempotencyKey, StringComparer.Ordinal)
                    .Where(g => g.Count() > 1)
                    .Select(g => g.Key)
                    .ToHashSet(StringComparer.Ordinal);
                var valid = new List<EditBindingRecord>();
                foreach (var record in records)
                {
                    if (record == null || duplicateKeys.Contains(record.IdempotencyKey)
                        || record.Items == null
                        || !EditCheckpointSafety.ValidStoredBindingRecord(
                            record.IdempotencyKey, record.PlanHash,
                            record.Items.Select(i => ((string?)i?.Id, (string?)i?.ItemId))))
                        continue;
                    valid.Add(record);
                }
                if (valid.Count != records.Count)
                    Log($"無効または重複したEditPlanバインディングを{records.Count - valid.Count}件スキップしました");
                lock (_editsLock)
                    _editBindings = valid.TakeLast(30).ToList();
            }
            catch (Exception ex) { Log("EditPlanバインディング復元に失敗: " + ex.Message); }
        }

        private static void PersistEditBindings(List<EditBindingRecord> records)
        {
            McpSettings.PrepareDirectory();
            string temp = EditsFilePath + ".tmp";
            File.WriteAllText(temp, JsonSerializer.Serialize(records, EditJson));
            File.Move(temp, EditsFilePath, true);
        }

        private void ForgetEditBindings(IEnumerable<string> itemIds)
        {
            var removed = new HashSet<string>(itemIds.Where(id => !string.IsNullOrEmpty(id)));
            if (removed.Count == 0) return;
            lock (_editsLock)
            {
                var updated = _editBindings.Select(b => b.Clone()).ToList();
                foreach (var record in updated)
                    record.Items.RemoveAll(i => removed.Contains(i.ItemId));
                try
                {
                    PersistEditBindings(updated);
                    _editBindings = updated;
                }
                catch (Exception ex)
                {
                    Log("EditPlanバインディング更新に失敗: " + ex.Message);
                }
            }
        }

        private static object DescribeBinding(EditBindingRecord record) => new
        {
            idempotency_key = record.IdempotencyKey,
            plan_hash = record.PlanHash,
            updated_at = record.UpdatedAt,
            items = record.Items.Select(i => new { id = i.Id, item_id = i.ItemId, revision = i.Revision }).ToArray()
        };

        private async Task<object> CreateCheckpoint(HttpListenerRequest req)
        {
            var body = await ReadBody(req);
            string reason = GetStr(body, "reason", "");
            if (reason.Length > 200)
                throw new ArgumentException("reason must be at most 200 characters");
            bool backup = GetBool(body, "backup", false);
            string id = "cp_" + Guid.NewGuid().ToString("N");
            // Capture the timeline, project identity, and save state in one UI
            // dispatch. Separate dispatches can observe different projects if
            // the user switches documents while a checkpoint is being created.
            var captured = Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                var tvm = vm == null ? null : GetPropObj(vm, "ActiveTimelineViewModel");
                var timelineId = tvm == null ? null : GetTimelineId(GetTimelineModel(tvm));
                var snapshotIds = SnapshotItemIds();
                var capturedProjectPath = CurrentProjectPath();
                var isSaved = CurrentProjectSaveState();
                return new
                {
                    ItemIds = snapshotIds,
                    ProjectPath = capturedProjectPath,
                    IsSaved = isSaved,
                    TimelineId = vm != null && tvm != null && timelineId != null &&
                        IsCurrentTimeline(vm, tvm, timelineId) ? timelineId : null
                };
            });
            var itemIds = captured.ItemIds;
            // An unavailable editor/timeline is not an empty timeline. Otherwise a
            // later rollback could delete every item under an empty checkpoint.
            if (itemIds == null)
                return Failure("ITEMS_UNAVAILABLE", "チェックポイント用のタイムラインを取得できません");
            try { EditCheckpointSafety.ValidateSnapshotItemIds(itemIds); }
            catch (ArgumentException)
            {
                return Failure("ITEM_IDS_AMBIGUOUS", "タイムラインのアイテムIDが不正または重複しています");
            }
            string? projectPath = captured.ProjectPath;
            string? backupPath = null;
            string? backupSha256 = null;
            string? backupWarning = null;
            if (backup)
            {
                if (string.IsNullOrEmpty(projectPath) || !File.Exists(projectPath))
                    backupWarning = "NO_PROJECT_FILE";
                else if (captured.IsSaved is not true ||
                         !CheckpointBackupSourceMatches(projectPath, captured.TimelineId))
                    backupWarning = "PROJECT_UNSAVED_OR_CHANGED";
                else
                {
                    try
                    {
                        Directory.CreateDirectory(CheckpointBackupDir);
                        backupPath = Path.Combine(CheckpointBackupDir, id + ".ymmp");
                        backupSha256 = EditCheckpointSafety.CopyBackupVerified(projectPath, backupPath);
                        // Copying is not a UI operation: edits or a project switch
                        // may occur while the source .ymmp is being read. Never
                        // advertise that copy as a restorable checkpoint.
                        if (!CheckpointBackupSourceMatches(projectPath, captured.TimelineId))
                        {
                            TryDeleteBackup(backupPath);
                            backupPath = null;
                            backupSha256 = null;
                            backupWarning = "PROJECT_CHANGED_DURING_BACKUP";
                        }
                    }
                    catch (Exception ex)
                    {
                        backupPath = null;
                        backupSha256 = null;
                        backupWarning = "BACKUP_FAILED:" + ex.Message;
                    }
                }
            }
            var record = new CheckpointRecord
            {
                Id = id,
                CreatedAt = DateTime.UtcNow.ToString("o"),
                Reason = reason,
                ProjectPath = projectPath,
                TimelineId = captured.TimelineId,
                BackupPath = backupPath,
                BackupSha256 = backupSha256,
                ItemIds = itemIds
            };
            List<CheckpointRecord> pruned;
            bool persisted = false;
            // Read, persist and publish under one lock. Concurrent checkpoint
            // requests must not overwrite each other's snapshots on disk.
            lock (_editsLock)
            {
                var kept = _checkpoints.Select(c => c.Clone()).ToList();
                kept.Add(record);
                pruned = kept.Count <= 20 ? new List<CheckpointRecord>() : kept.Take(kept.Count - 20).ToList();
                if (pruned.Count > 0)
                    kept = kept.TakeLast(20).ToList();
                try
                {
                    PersistCheckpoints(kept);
                    _checkpoints = kept;
                    persisted = true;
                }
                catch (Exception ex)
                {
                    Log("チェックポイント保存に失敗: " + ex.Message);
                }
            }
            // Do not dispatch to the UI thread for active-file protection while
            // holding _editsLock; that can deadlock against an editor callback.
            if (!persisted)
            {
                TryDeleteBackup(backupPath);
                return Failure("CHECKPOINT_NOT_SAVED", "チェックポイントを保存できませんでした");
            }
            foreach (var old in pruned)
                TryDeleteBackup(old.BackupPath);
            return new
            {
                success = true,
                checkpoint_id = record.Id,
                created_at = record.CreatedAt,
                reason = record.Reason,
                item_count = record.ItemIds.Count,
                project_path = record.ProjectPath,
                timeline_id = record.TimelineId,
                backup_path = record.BackupPath,
                backup_sha256 = record.BackupSha256,
                backup_warning = backupWarning,
                note = "Rollback deletes items added after this snapshot. Deleted items and property edits are not restored unless you open backup_path."
            };
        }

        private bool CheckpointBackupSourceMatches(string projectPath, string? timelineId)
        {
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                var active = vm == null ? null : GetPropObj(vm, "ActiveTimelineViewModel");
                var activeId = active == null ? null : GetTimelineId(GetTimelineModel(active));
                return EditCheckpointSafety.IsStableSavedCheckpointSource(
                    projectPath, CurrentProjectPath(), CurrentProjectSaveState(),
                    timelineId, activeId);
            });
        }

        private object ListCheckpoints()
        {
            lock (_editsLock)
            {
                return new
                {
                    success = true,
                    checkpoints = _checkpoints.Select(DescribeCheckpoint).Reverse().ToArray()
                };
            }
        }

        private object GetCheckpoint(string id)
        {
            lock (_editsLock)
            {
                var record = _checkpoints.FirstOrDefault(c => c.Id == id);
                if (record == null) return Failure("CHECKPOINT_NOT_FOUND", "チェックポイントが見つかりません: " + id);
                return DescribeCheckpoint(record, includeItems: true);
            }
        }

        private async Task<object> RollbackCheckpoint(HttpListenerRequest req, bool restoreOnly = false)
        {
            var body = await ReadBody(req);
            string id = GetStr(body, "checkpoint_id", "");
            if (!CheckpointIdPattern.IsMatch(id))
                throw new ArgumentException("checkpoint_id is invalid");
            CheckpointRecord? record;
            lock (_editsLock)
                record = _checkpoints.FirstOrDefault(c => c.Id == id);
            if (record == null)
                return Failure("CHECKPOINT_NOT_FOUND", "チェックポイントが見つかりません: " + id);

            // The legacy mode only removes newly added items. Opt-in backup
            // restoration opens the original on-disk checkpoint as a separate
            // project, restoring deletions and property changes without writing
            // over the current project file.
            bool restoreBackup = GetBool(body, "restore_backup", restoreOnly);
            if (restoreOnly && !restoreBackup)
                return Failure("INVALID_ARGUMENT", "restore-backup cannot perform an item rollback");
            if (restoreBackup)
            {
                if (!GetBool(body, "confirm_restore_backup", false))
                    return Failure("RESTORE_CONFIRMATION_REQUIRED",
                        "restore_backup requires confirm_restore_backup=true");
                return await RestoreCheckpointBackup(record);
            }

            // Native item IDs are only meaningful within the project that created
            // the checkpoint. Unknown/unsaved projects cannot be safely matched.
            if (!EditCheckpointSafety.SameProject(record.ProjectPath, CurrentProjectPath()))
                return Failure("CHECKPOINT_PROJECT_MISMATCH", "チェックポイント作成時と現在のプロジェクトが異なります");
            try { EditCheckpointSafety.ValidateSnapshotItemIds(record.ItemIds); }
            catch (ArgumentException)
            {
                return Failure("ITEM_IDS_AMBIGUOUS", "チェックポイントのアイテムIDが不正または重複しています");
            }
            var kept = new HashSet<string>(record.ItemIds, StringComparer.Ordinal);
            return Application.Current.Dispatcher.Invoke(() =>
            {
                // The initial HTTP-thread check is insufficient: a project may
                // change while waiting for the UI dispatcher. Revalidate on the
                // UI thread immediately before any destructive timeline edit.
                if (!EditCheckpointSafety.SameProject(record.ProjectPath, CurrentProjectPath()))
                    return Failure("CHECKPOINT_PROJECT_MISMATCH",
                        "チェックポイント作成時と現在のプロジェクトが異なります");
                var vm = GetMainViewModel();
                if (vm == null) return Failure("NO_MAIN_VIEW_MODEL", "VM失敗");
                var tvm = GetPropObj(vm, "ActiveTimelineViewModel");
                if (tvm == null) return Failure("NO_TIMELINE", "TVM失敗");
                var timeline = GetTimelineModel(tvm);
                var timelineError = EditCheckpointSafety.ItemRollbackTimelineError(record.TimelineId, GetTimelineId(timeline));
                if (timelineError != null)
                    return Failure(timelineError, "チェックポイントを作成したタイムラインを確認できません");
                var rawItems = GetPropEnum(tvm, "Items");
                if (rawItems == null) return Failure("ITEMS_UNAVAILABLE", "Items失敗");
                var currentIds = new List<string>();
                var toRemove = new List<object>();
                foreach (var iv in rawItems)
                {
                    var info = ReadItemInfo(iv);
                    string itemId = GetItemIdentity(info.item).id;
                    currentIds.Add(itemId);
                    if (!kept.Contains(itemId))
                        toRemove.Add(info.item);
                }
                // A duplicated/empty live identity makes deletion ambiguous even if
                // the checkpoint itself was valid. Fail before removing any items.
                try { EditCheckpointSafety.ValidateSnapshotItemIds(currentIds); }
                catch (ArgumentException)
                {
                    return Failure("ITEM_IDS_AMBIGUOUS", "現在のタイムラインのアイテムIDが不正または重複しています");
                }
                var currentSet = new HashSet<string>(currentIds, StringComparer.Ordinal);
                var missingSnapshot = record.ItemIds.Where(itemId => !currentSet.Contains(itemId)).ToArray();
                if (toRemove.Count == 0)
                {
                    return new
                    {
                        success = true,
                        checkpoint_id = record.Id,
                        removed = 0,
                        item_ids = Array.Empty<string>(),
                        missing_from_snapshot = missingSnapshot,
                        backup_path = record.BackupPath,
                        note = missingSnapshot.Length == 0
                            ? "No items were added after the checkpoint."
                            : "Some snapshot items are gone and cannot be recreated. Open backup_path for a full restore if one exists."
                    };
                }
                if (!IsCurrentTimeline(vm, tvm, record.TimelineId!))
                    return Failure("CHECKPOINT_TIMELINE_MISMATCH", "チェックポイント作成時と現在のタイムラインが異なります");
                currentSet.IntersectWith(kept);
                bool VerifyRemoval()
                {
                    if (!IsCurrentTimeline(vm, tvm, record.TimelineId!))
                        return false;
                    var observed = GetPropEnum(tvm, "Items")?.Cast<object>()
                        .Select(iv => GetItemIdentity(ReadItemInfo(iv).item).id).ToArray();
                    return EditCheckpointSafety.MatchesRollbackInventory(currentSet, observed) &&
                        EditCheckpointSafety.SameProject(record.ProjectPath, CurrentProjectPath()) &&
                        IsCurrentTimeline(vm, tvm, record.TimelineId!);
                }
                var deleted = TryRemoveTimelineItems(tvm, toRemove, expectedTimeline: timeline,
                    verifyRemoval: VerifyRemoval);
                if (!deleted.ok) return deleted.payload;
                return new
                {
                    success = true,
                    checkpoint_id = record.Id,
                    removed = toRemove.Count,
                    item_ids = toRemove.Select(item => GetItemIdentity(item).id).ToArray(),
                    missing_from_snapshot = missingSnapshot,
                    backup_path = record.BackupPath,
                    note = missingSnapshot.Length == 0
                        ? "Items added after the checkpoint were deleted. Property mutations on surviving items were not reverted."
                        : "Some snapshot items are gone and cannot be recreated. Open backup_path for a full restore if one exists."
                };
            });
        }

        private async Task<object> RestoreCheckpointBackup(CheckpointRecord record)
        {
            using var backup = EditCheckpointSafety.OpenVerifiedBackup(record.BackupPath, CheckpointBackupDir,
                record.Id, record.ProjectPath, CurrentProjectPath(), record.BackupSha256);
            if (backup == null)
                return Failure("CHECKPOINT_BACKUP_UNAVAILABLE",
                    "保存済みの同一プロジェクトに属する安全なバックアップがありません");
            return await RunOnUi(async () =>
            {
                // The verified backup still denies writes and replacement.
                // Recheck the live project before invoking the host.
                if (!EditCheckpointSafety.SameProject(record.ProjectPath, CurrentProjectPath()))
                    return (object)Failure("CHECKPOINT_PROJECT_MISMATCH",
                        "チェックポイント作成時と現在のプロジェクトが異なります");
                if (CurrentProjectSaveState() is not true)
                    return (object)Failure("UNSAVED_CHANGES",
                        "保存状態が不明か未保存の変更があります。保存してから復元してください");
                var result = await EditCheckpointSafety.VerifyBackupOpenAsync(
                    () => StartObservableBackupOpen(backup.BackupPath),
                    () => EditCheckpointSafety.IsStableSavedProject(
                        backup.BackupPath, CurrentProjectPath(), CurrentProjectSaveState()));
                if (result == EditCheckpointSafety.BackupOpenResult.Unavailable)
                    return (object)Failure("OPEN_METHOD_UNAVAILABLE",
                        "YMM4でバックアップの読み込み完了を確認できるメソッドが見つかりません");
                if (result != EditCheckpointSafety.BackupOpenResult.Verified)
                    return (object)new
                    {
                        success = false,
                        error_code = "RESTORE_OUTCOME_UNKNOWN",
                        error = "バックアップが保存済みプロジェクトとして開かれたことを確認できません",
                        outcome_unknown = true,
                        checkpoint_id = record.Id,
                        backup_path = record.BackupPath
                    };
                return (object)new
                {
                    success = true,
                    action = "restore_backup",
                    checkpoint_id = record.Id,
                    backup_path = record.BackupPath,
                    backup_sha256 = record.BackupSha256,
                    backup_bytes = backup.ByteLength,
                    backup_last_write_utc = backup.LastWriteUtc.ToString("O"),
                    original_project_path = record.ProjectPath,
                    note = "バックアップを別プロジェクトとして開きました。元のプロジェクトは上書きしていません。チェックポイント領域のコピーは将来整理されるため、編集を続ける前に別の場所へ名前を付けて保存してください。"
                };
            });
        }

        private Task? StartObservableBackupOpen(string path)
        {
            const BindingFlags flags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;
            var main = ResolveTarget("Main");
            foreach (var host in new[] { main, main == null ? null : GetMainModel(main), ResolveTarget("Project") })
            {
                if (host == null) continue;
                var type = host.GetType();
                var methods = type.GetMethods(flags);
                foreach (string name in OpenMethodHints)
                {
                    var method = methods.FirstOrDefault(candidate =>
                        (candidate.Name.Equals(name, StringComparison.OrdinalIgnoreCase) ||
                         candidate.Name.Equals(name + "Async", StringComparison.OrdinalIgnoreCase)) &&
                        ExportInvocationPolicy.AcceptsObservableProjectOpen(candidate));
                    if (method != null)
                        return ExportInvocationPolicy.InvokeProjectPathMethod(method, host, path);
                }
                foreach (string name in OpenMethodHints)
                {
                    if (type.GetProperty(name + "Command", flags)?.GetValue(host) is ICommand command &&
                        ExportInvocationPolicy.FindAwaitableCommand(command) is MethodInfo execute &&
                        command.CanExecute(path))
                        return ExportInvocationPolicy.InvokeProjectPathMethod(execute, command, path);
                }
            }
            return null;
        }

        private bool? CurrentProjectSaveState()
        {
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                if (vm == null) return (bool?)null;
                var model = GetMainModel(vm);
                object? state = GetPropValue(vm, "IsSaved") ??
                    (model == null ? null : GetPropValue(model, "IsSaved"));
                return state is bool saved ? saved : (bool?)null;
            });
        }

        private string? CurrentProjectPath()
        {
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                if (vm == null) return null;
                var model = GetMainModel(vm);
                string? path = GetPropValue(vm, "ProjectFilePath")?.ToString()
                    ?? (model == null ? null : GetPropObj(model, "ProjectFilePath")?.ToString());
                return string.IsNullOrWhiteSpace(path) ? null : path;
            });
        }

        private List<CheckpointRecord> SnapshotCheckpoints()
        {
            lock (_editsLock)
                return _checkpoints.Select(c => c.Clone()).ToList();
        }

        private void RestoreCheckpoints()
        {
            try
            {
                if (!File.Exists(CheckpointsFilePath)) return;
                var records = JsonSerializer.Deserialize<List<CheckpointRecord>>(File.ReadAllText(CheckpointsFilePath), EditJson);
                if (records == null) return;
                // Treat the persisted index as untrusted state. Malformed IDs or
                // duplicate native identities must not authorize later deletion.
                var valid = new List<CheckpointRecord>();
                foreach (var record in records)
                {
                    if (record == null || string.IsNullOrEmpty(record.Id) ||
                        !CheckpointIdPattern.IsMatch(record.Id) || record.ItemIds == null)
                        continue;
                    try { EditCheckpointSafety.ValidateSnapshotItemIds(record.ItemIds); }
                    catch (ArgumentException) { continue; }
                    valid.Add(record);
                }
                lock (_editsLock)
                    _checkpoints = valid.TakeLast(20).ToList();
            }
            catch (Exception ex) { Log("チェックポイント復元に失敗: " + ex.Message); }
        }

        private static void PersistCheckpoints(List<CheckpointRecord> records)
        {
            McpSettings.PrepareDirectory();
            string temp = CheckpointsFilePath + ".tmp";
            File.WriteAllText(temp, JsonSerializer.Serialize(records, EditJson));
            File.Move(temp, CheckpointsFilePath, true);
        }

        private void TryDeleteBackup(string? path)
        {
            if (!EditCheckpointSafety.IsOwnedBackupPath(path, CheckpointBackupDir)) return;
            // A restored backup may be the active document. On shutdown or an
            // unavailable editor, skip pruning rather than delete blindly.
            string? activeProject;
            try { activeProject = CurrentProjectPath(); }
            catch (Exception ex) when (ex is InvalidOperationException or TaskCanceledException)
            {
                return;
            }
            if (!EditCheckpointSafety.CanPruneBackup(path, CheckpointBackupDir, activeProject))
                return;
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }

        private static object DescribeCheckpoint(CheckpointRecord record) => DescribeCheckpoint(record, false);

        private static object DescribeCheckpoint(CheckpointRecord record, bool includeItems) => new
        {
            checkpoint_id = record.Id,
            created_at = record.CreatedAt,
            reason = record.Reason,
            item_count = record.ItemIds.Count,
            project_path = record.ProjectPath,
            timeline_id = record.TimelineId,
            backup_path = record.BackupPath,
            backup_sha256 = record.BackupSha256,
            item_ids = includeItems ? record.ItemIds.ToArray() : null
        };

        private sealed class EditBoundItem
        {
            public string Id { get; set; } = "";
            public string ItemId { get; set; } = "";
            public string? Revision { get; set; }
        }

        private sealed class EditBindingRecord
        {
            public string IdempotencyKey { get; set; } = "";
            public string PlanHash { get; set; } = "";
            public string UpdatedAt { get; set; } = "";
            public List<EditBoundItem> Items { get; set; } = new();

            public EditBindingRecord Clone() => new()
            {
                IdempotencyKey = IdempotencyKey,
                PlanHash = PlanHash,
                UpdatedAt = UpdatedAt,
                Items = Items.Select(i => new EditBoundItem { Id = i.Id, ItemId = i.ItemId, Revision = i.Revision }).ToList()
            };
        }

        private sealed class CheckpointRecord
        {
            public string Id { get; set; } = "";
            public string CreatedAt { get; set; } = "";
            public string Reason { get; set; } = "";
            public string? ProjectPath { get; set; }
            public string? TimelineId { get; set; }
            public string? BackupPath { get; set; }
            public string? BackupSha256 { get; set; }
            public List<string> ItemIds { get; set; } = new();

            public CheckpointRecord Clone() => new()
            {
                Id = Id,
                CreatedAt = CreatedAt,
                Reason = Reason,
                ProjectPath = ProjectPath,
                TimelineId = TimelineId,
                BackupPath = BackupPath,
                BackupSha256 = BackupSha256,
                ItemIds = ItemIds.ToList()
            };
        }
    }
}
