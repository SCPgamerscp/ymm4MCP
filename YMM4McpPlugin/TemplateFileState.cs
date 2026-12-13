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
            => original == current && (current == null || backupPath != null);

        internal static TemplateFileState? ReadChanged(string path, TemplateFileState? previous)
        {
            var written = Read(path);
            return written == previous ? null : written;
        }
    }
}
