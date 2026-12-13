using System.Text.Json;
using YMM4McpPlugin;

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

using (var json = JsonDocument.Parse("""{"fps":60,"width":1920,"height":1080}"""))
{
    var settings = TemplateVideoSettings.Parse(json.RootElement);
    Check(settings.Matches((60, 1920, 1080)), "a matching source template must be accepted");
    Check(!settings.Matches((30, 1920, 1080)), "a changed source FPS must block the save");
    Check(!settings.Matches((60, 1280, 1080)), "a changed source width must block the save");
    Check(!settings.Matches((60, 1920, null)), "an unknown source height must block the save");
}
using (var json = JsonDocument.Parse("""{"fps":60}"""))
{
    Check(TemplateVideoSettings.Parse(json.RootElement).Matches((60, null, null)),
        "only reviewed video settings are required");
}
foreach (var invalid in new[] { "[]", "{}", """{"fps":true}""", """{"fps":241}""",
             """{"width":1920,"width":1280}""", """{"height":0}""", """{"rate":60}""" })
{
    using var json = JsonDocument.Parse(invalid);
    bool rejected = false;
    try { _ = TemplateVideoSettings.Parse(json.RootElement); }
    catch (ArgumentException) { rejected = true; }
    Check(rejected, "invalid template video settings must be rejected: " + invalid);
}

string root = Path.Combine(Path.GetTempPath(), "ymm4-backup-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
try
{
    string source = Path.Combine(root, "project.ymmp");
    string backups = Path.Combine(root, "backups");
    string template = Path.Combine(root, "template.ymmp");
    Check(TemplateFileState.Read(template) == null, "a missing destination must not yield saved-file metadata");
    File.WriteAllText(template, "");
    Check(TemplateFileState.Read(template) == null, "an empty destination must not yield saved-file metadata");
    File.WriteAllText(template, "original");
    File.SetLastWriteTimeUtc(template, new DateTime(2026, 12, 2, 14, 0, 0, DateTimeKind.Utc));
    var fileInfo = new FileInfo(template);
    using (var json = JsonDocument.Parse(JsonSerializer.Serialize(new
    {
        bytes = fileInfo.Length,
        last_write_utc = fileInfo.LastWriteTimeUtc.ToString("O"),
    })))
    {
        var expected = TemplateFileState.Parse(json.RootElement);
        Check(TemplateFileState.Read(template) == expected, "capture the exact saved size and UTC timestamp");
        Check(TemplateFileState.CanOverwriteAfterBackup(expected, TemplateFileState.Read(template), "backup.ymmp"),
            "an unchanged file with a completed backup may be overwritten");
        Check(!TemplateFileState.CanOverwriteAfterBackup(expected, TemplateFileState.Read(template), null),
            "an existing file without a backup must not be overwritten");
        Check(!TemplateFileState.CanOverwriteAfterBackup(null, TemplateFileState.Read(template), null) &&
              TemplateFileState.CanOverwriteAfterBackup(null, null, null),
            "allow a new file only when the destination remained absent");
        Check(expected.Matches(template), "an unchanged source must still be usable");
        Check(TemplateFileState.ReadChanged(template, expected) == null,
            "an unchanged overwrite destination must not verify a new save");
        Check(TemplateFileState.ReadChanged(template, null) == expected,
            "a new nonempty destination must expose its saved metadata");
        Check(TemplateFileState.VerifiesCurrentSave(template, expected, wasSaved: true, isSaved: true),
            "a clean project with an existing file can report a successful no-op save");
        Check(!TemplateFileState.VerifiesCurrentSave(template, expected, wasSaved: false, isSaved: true),
            "an unchanged destination cannot verify saving dirty edits");
        File.AppendAllText(template, "-updated");
        File.SetLastWriteTimeUtc(template, expected.LastWriteUtc);
        Check(!TemplateFileState.CanOverwriteAfterBackup(expected, TemplateFileState.Read(template), "backup.ymmp"),
            "a file that changed during the backup must not be overwritten");
        Check(!expected.Matches(template), "a source with changed length must block opening");
        Check(TemplateFileState.ReadChanged(template, expected)?.Bytes > expected.Bytes,
            "a length change must verify an overwrite");
        Check(TemplateFileState.VerifiesCurrentSave(template, expected, wasSaved: false, isSaved: true),
            "a changed destination and a saved project verify an ordinary save");
        Check(TemplateFileState.VerifiesCurrentSave(template, null, wasSaved: false, isSaved: true),
            "a newly created nonempty destination can verify an ordinary save");
        foreach (bool? isSaved in new bool?[] { false, null })
            Check(!TemplateFileState.VerifiesCurrentSave(template, expected, wasSaved: false, isSaved),
                "a changed file is insufficient when YMM4 cannot confirm that editing state was saved");
        File.WriteAllText(template, "replaced");
        File.SetLastWriteTimeUtc(template, expected.LastWriteUtc.AddSeconds(10));
        Check(!expected.Matches(template), "a same-size replacement must block opening");
        Check(TemplateFileState.ReadChanged(template, expected) is { } changed &&
              changed.Bytes == expected.Bytes && changed.LastWriteUtc > expected.LastWriteUtc,
            "a same-size overwrite with a different modification time must verify");
        File.WriteAllText(template, "");
        Check(TemplateFileState.ReadChanged(template, expected) == null,
            "an overwrite leaving an empty file must not verify");
        Check(!TemplateFileState.VerifiesCurrentSave(template, expected, wasSaved: true, isSaved: true),
            "an empty destination cannot verify a save even if the host reports a saved project");
        File.Delete(template);
        Check(!expected.Matches(template), "a missing source must block opening");
        Check(TemplateFileState.ReadChanged(template, expected) == null,
            "an overwrite leaving no file must not verify");
    }
    Check(ProjectBackup.CanUseSaveDestination(source, overwrite: false),
        "a new destination must pass the initial save check");
    Check(ProjectBackup.IsNewSaveDestinationAvailable(source),
        "template preflight must accept a new destination in an existing folder");
    Check(!ProjectBackup.IsNewSaveDestinationAvailable(Path.Combine(root, "missing", "project.ymmp")),
        "template preflight must reject a missing destination parent");
    string queuedDirectory = Directory.CreateDirectory(Path.Combine(root, "queued")).FullName;
    string queuedSave = Path.Combine(queuedDirectory, "copy.ymmp");
    Check(ProjectBackup.IsNewSaveDestinationAvailable(queuedSave),
        "the destination must be available before waiting for YMM4");
    Directory.Delete(queuedDirectory);
    Check(!ProjectBackup.IsNewSaveDestinationAvailable(queuedSave),
        "rechecking a save must reject a parent removed during the wait");
    File.WriteAllText(queuedDirectory, "replaced the destination parent");
    Check(!ProjectBackup.IsNewSaveDestinationAvailable(queuedSave),
        "rechecking a save must reject a parent replaced by a file");
    File.WriteAllText(source, "created while the save waits for the UI");
    Check(!ProjectBackup.IsNewSaveDestinationAvailable(source) &&
          !ProjectBackup.IsNewSaveDestinationAvailable(Path.Combine(source, "project.ymmp")),
        "template preflight must reject a file as the destination or its parent");
    Check(!ProjectBackup.CanUseSaveDestination(source, overwrite: false),
        "a file created while the save waited must block a no-overwrite save");
    Check(ProjectBackup.CanUseSaveDestination(source, overwrite: true) &&
          File.ReadAllText(source) == "created while the save waits for the UI",
        "an explicit overwrite may proceed without modifying the file during validation");
    File.Delete(source);
    Directory.CreateDirectory(source);
    Check(!ProjectBackup.IsNewSaveDestinationAvailable(source),
        "template preflight must reject a directory at the destination");
    Check(!ProjectBackup.CanUseSaveDestination(source, overwrite: false) &&
          !ProjectBackup.CanUseSaveDestination(source, overwrite: true),
        "an existing directory cannot be used as a save file");
    Directory.Delete(source);
    Check(ProjectBackup.BeforeOverwrite(source, backups) == null,
        "missing project must not create a backup");
    File.WriteAllText(source, "original project");
    var original = TemplateFileState.Read(source);
    string? snapshot = ProjectBackup.BeforeOverwrite(source, backups);
    Check(snapshot != null && File.Exists(snapshot) && File.ReadAllText(snapshot) == "original project",
        "a completed backup must contain the original project bytes");
    Check(Directory.GetFiles(backups, "*.partial").Length == 0,
        "a successful backup must not leave a partial file");
    Check(TemplateFileState.CheckSaveAsDestination(source, root, true, original, snapshot, out var ready) == null &&
          ready == original, "an unchanged backed-up destination can proceed to Save As");
    File.WriteAllText(source, "modified project");
    Check(File.ReadAllText(snapshot!) == "original project",
        "later project edits must not mutate the recovery snapshot");

    File.WriteAllBytes(source, Array.Empty<byte>());
    Check(TemplateFileState.CheckSaveAsDestination(source, root, true, original, snapshot, out var truncated)?.Code
          == "SAVE_DESTINATION_CHANGED" && truncated == null,
        "a destination truncated after backup must be treated as a changed overwrite");
    Check(!TemplateFileState.CanOverwriteAfterBackup(null, truncated, snapshot),
        "an existing backup must block overwriting an unverified destination");
    bool emptyRejected = false;
    try { ProjectBackup.BeforeOverwrite(source, backups); }
    catch (InvalidDataException) { emptyRejected = true; }
    Check(emptyRejected, "empty projects must not be published as restorable backups");
    Check(Directory.GetFiles(backups, "*.ymmp").Length == 1
        && Directory.GetFiles(backups, "*.partial").Length == 0,
        "a rejected empty backup must not leave published or staged files");

    // An existing exclusive writer must prevent a potentially inconsistent
    // snapshot; never silently copy a project being actively overwritten.
    File.WriteAllText(source, "actively edited");
    using (var writer = new FileStream(source, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
    {
        bool lockedRejected = false;
        try { ProjectBackup.BeforeOverwrite(source, backups); }
        catch (IOException) { lockedRejected = true; }
        Check(lockedRejected, "an exclusively locked project must not be backed up");
    }
    Check(Directory.GetFiles(backups, "*.ymmp").Length == 1
        && Directory.GetFiles(backups, "*.partial").Length == 0,
        "a locked source must not leave a misleading recovery point");

    File.Delete(source);
    Check(TemplateFileState.CheckSaveAsDestination(source, root, true, original, snapshot, out _)?.Code
          == "SAVE_DESTINATION_CHANGED",
        "a destination deleted after backup must not be recreated by the pending overwrite");
    Directory.CreateDirectory(source);
    Check(TemplateFileState.CheckSaveAsDestination(source, root, true, original, snapshot, out _)?.Code
          == "SAVE_DESTINATION_CHANGED",
        "a directory replacing the backed-up file must block the overwrite");
    Check(File.ReadAllText(snapshot!) == "original project",
        "the backup remains available after the destination disappears");
}
finally { Directory.Delete(root, recursive: true); }

Console.WriteLine("Project backup integrity tests passed");
