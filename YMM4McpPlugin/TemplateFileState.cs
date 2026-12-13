using System;
using System.IO;
using System.Text.Json;

namespace YMM4McpPlugin
{
    internal readonly record struct TemplateFileState(long Bytes, DateTime LastWriteUtc)
    {
        internal static TemplateFileState Parse(JsonElement value)
        {
            if (value.ValueKind != JsonValueKind.Object ||
                !value.TryGetProperty("bytes", out var size) || size.ValueKind != JsonValueKind.Number ||
                !size.TryGetInt64(out long bytes) || bytes <= 0 ||
                !value.TryGetProperty("last_write_utc", out var modified) ||
                modified.ValueKind != JsonValueKind.String ||
                !modified.TryGetDateTime(out DateTime lastWriteUtc) || lastWriteUtc.Kind != DateTimeKind.Utc)
                throw new ArgumentException("expected_template_file requires a positive size and a UTC timestamp");
            return new(bytes, lastWriteUtc);
        }

        internal static TemplateFileState? Read(string path)
        {
            try
            {
                var file = new FileInfo(path);
                return file.Exists && file.Length > 0
                    ? new TemplateFileState(file.Length, file.LastWriteTimeUtc) : null;
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
        }

        internal bool Matches(string path) => Read(path) == this;

        internal static bool CanOverwriteAfterBackup(
            TemplateFileState? original, TemplateFileState? current, string? backupPath)
            => original == current && (current != null) == (backupPath != null);

        internal static (string Code, string Message)? CheckSaveAsDestination(
            string path, string parent, bool overwrite, TemplateFileState? original, string? backupPath,
            out TemplateFileState? beforeSave)
        {
            beforeSave = Read(path);
            // A disappeared or truncated file must surface the backed-up overwrite
            // failure before the generic checks for a new destination.
            if (overwrite && !CanOverwriteAfterBackup(original, beforeSave, backupPath))
                return ("SAVE_DESTINATION_CHANGED", "保存先がバックアップの前後で変更されたため、上書きせず停止しました");
            if (!Directory.Exists(parent))
                return ("DIRECTORY_NOT_FOUND", "保存先フォルダがありません: " + parent);
            if (!ProjectBackup.CanUseSaveDestination(path, overwrite) || (beforeSave != null && !overwrite))
                return ("FILE_EXISTS", "保存先に既存のファイルまたはフォルダがあります");
            if (beforeSave == null && !ProjectBackup.IsNewSaveDestinationAvailable(path))
                return ("SAVE_DESTINATION_UNAVAILABLE", "保存先に新しいプロジェクトを作成できることを確認できません");
            return null;
        }

        internal static TemplateFileState? ReadChanged(string path, TemplateFileState? previous)
        {
            var written = Read(path);
            return written == previous ? null : written;
        }

        internal static bool VerifiesCurrentSave(
            string path, TemplateFileState? beforeSave, bool? wasSaved, bool? isSaved)
        {
            var written = Read(path);
            return isSaved is true && written != null && (wasSaved is true || written != beforeSave);
        }
    }
}
