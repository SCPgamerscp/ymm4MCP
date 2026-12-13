using YMM4McpPlugin;
using System.Text.Json;

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

static DuckingVoiceGuard ReadVoiceGuard(string json)
{
    using var document = JsonDocument.Parse(json);
    return DuckingVoiceGuard.Parse(document.RootElement);
}

const string voices = """
    {"all_voices":true,"items":[{"item_id":"voice:1","frame":20,"length":10},
                                {"item_id":"voice:2","frame":40,"length":5}]}
    """;
var automaticDucking = ReadVoiceGuard(voices);
var selectedDucking = ReadVoiceGuard(voices.Replace("true", "false"));
var firstVoice = ("voice:1", (int?)20, (int?)10);
var secondVoice = ("voice:2", (int?)40, (int?)5);
var newVoice = ("voice:3", (int?)50, (int?)5);
Check(automaticDucking.Matches(new[] { secondVoice, firstVoice }),
    "Ducking guard is independent of timeline enumeration order");
Check(!automaticDucking.Matches(new[] { firstVoice, secondVoice, newVoice }),
    "Automatic ducking must reject newly added voice items");
Check(selectedDucking.Matches(new[] { firstVoice, secondVoice, newVoice }),
    "Explicitly selected ducking must ignore newly added unselected voices");
Check(!selectedDucking.Matches(new[] { firstVoice, newVoice }),
    "A removed voice item must invalidate an explicit selection");
Check(!selectedDucking.Matches(new[] { firstVoice, secondVoice, firstVoice }),
    "A duplicate selected ID must invalidate ducking");
Check(!automaticDucking.Matches(new[] { ("voice:1", (int?)21, (int?)10), secondVoice }),
    "Moving a voice item must invalidate ducking");
Check(!automaticDucking.Matches(new[] { firstVoice, ("voice:2", (int?)40, (int?)6) }),
    "Trimming a voice item must invalidate ducking");
Check(!automaticDucking.Matches(new[] { firstVoice, ("voice:2", (int?)null, (int?)5) }),
    "Unreadable voice timing cannot authorize an edit");
var scopedDucking = ReadVoiceGuard(voices.Replace("\"items\"",
    "\"overlap_range\":{\"start_frame\":20,\"end_frame\":45},\"items\""));
var beforeBgm = ("voice:before", (int?)10, (int?)10);
var afterBgm = ("voice:after", (int?)45, (int?)5);
Check(scopedDucking.MatchesBgmRange(20, 25) && !scopedDucking.MatchesBgmRange(20, 26)
    && !scopedDucking.MatchesBgmRange(21, 24), "Moving or resizing the BGM must invalidate its overlap range");
Check(scopedDucking.Matches(new[] { beforeBgm, firstVoice, secondVoice, afterBgm }),
    "Voices wholly outside the BGM, including both boundaries, must not affect the scoped guard");
Check(!scopedDucking.Matches(new[] { ("voice:before", (int?)11, (int?)10), firstVoice, secondVoice }),
    "Extending a voice into the BGM range must invalidate the scoped guard");
Check(!scopedDucking.Matches(new[] { firstVoice, ("voice:2", (int?)45, (int?)5) }),
    "Moving a planned voice out of the BGM range must invalidate the scoped guard");
Check(!scopedDucking.Matches(new[] { firstVoice, secondVoice, ("voice:unknown", (int?)null, (int?)10) }),
    "Unreadable timing cannot prove that a voice is outside the BGM range");
foreach (var invalid in new[] { voices.Replace("voice:2", "voice:1"),
    voices.Replace("true", "0"), voices.Replace("40", "-1"), voices.Replace("40", "2147483647") })
{
    bool rejected = false;
    try { ReadVoiceGuard(invalid); }
    catch (ArgumentException) { rejected = true; }
    Check(rejected, "A malformed ducking guard must be rejected");
}
Check(DuckingVoiceGuard.MatchesBaseVolume(100, [], [100.0], null) &&
    DuckingVoiceGuard.MatchesBaseVolume(100, [0], [100.0], null) &&
    DuckingVoiceGuard.MatchesBaseVolume(100, [], [], 100.0),
    "Both implicit and explicit frame-zero Volume must remain supported");
Check(!DuckingVoiceGuard.MatchesBaseVolume(100, [15], [100.0, 60.0], null) &&
    !DuckingVoiceGuard.MatchesBaseVolume(100, [], [60.0], null),
    "A manually inserted key or changed baseline must stop ducking at the host");
Check(DuckingVoiceGuard.CanWriteVolumeAt(0, 100, null, [0], [100.0], null),
    "Only the initial point may update a verified baseline at frame zero");
string knownVolume = DuckingVoiceGuard.VolumeRevision([0, 15], [100.0, 100.0], null);
Check(DuckingVoiceGuard.CanWriteVolumeAt(20, null, knownVolume, [0, 15], [100.0, 100.0], null),
    "A later key can be inserted when the prior curve remains unchanged");
Check(!DuckingVoiceGuard.CanWriteVolumeAt(20, null, knownVolume, [0, 15], [100.0, 70.0], null),
    "A manual edit to an earlier Volume value must stop a later insertion");
Check(!DuckingVoiceGuard.CanWriteVolumeAt(20, null, knownVolume, [0], [100.0], null),
    "A removed Volume key must stop a later insertion");
Check(!DuckingVoiceGuard.CanWriteVolumeAt(20, null, knownVolume, [0, 15, 25], [100.0, 100.0, 70.0], null),
    "A newly inserted key at another frame must stop a later insertion");
string occupiedVolume = DuckingVoiceGuard.VolumeRevision([0, 15, 20], [100.0, 100.0, 70.0], null);
Check(!DuckingVoiceGuard.CanWriteVolumeAt(20, null, occupiedVolume, [0, 15, 20], [100.0, 100.0, 70.0], null),
    "A manual Volume key at the next ducking point must not be overwritten");
Check(!DuckingVoiceGuard.CanWriteVolumeAt(0, null, knownVolume, [0, 15], [100.0, 100.0], null),
    "Frame zero cannot be overwritten after ducking starts");
Check(!DuckingVoiceGuard.CanWriteVolumeAt(20, null, null, [0, 15], [100.0, 100.0], null),
    "A later insertion must provide the verified prior Volume revision");
var implicitVolume = new { Frames = Array.Empty<int>(), DefaultValue = 100.0 };
Check(DuckingVoiceGuard.MatchesBaseVolume(100,
        KeyframeMutationVerification.ReadFrames(implicitVolume),
        KeyframeMutationVerification.ReadValues(implicitVolume),
        KeyframeMutationVerification.ReadDefaultValue(implicitVolume)),
    "A genuinely absent Values list may use the readable default volume");
var unreadableVolume = new UnreadableVolumeAnimation();
Check(KeyframeMutationVerification.ReadFrames(unreadableVolume).Count == 0 &&
      KeyframeMutationVerification.ReadDefaultValue(unreadableVolume) == 100,
    "The failing Volume fixture must expose empty Frames and a matching default");
bool volumeReadFailed = false;
try { KeyframeMutationVerification.ReadValues(unreadableVolume); }
catch (System.Reflection.TargetInvocationException ex) when
    (ex.InnerException is InvalidOperationException)
{
    volumeReadFailed = true;
}
Check(volumeReadFailed, "A throwing Values getter must not be mistaken for an absent Values list");
static void Reject(string? id, string? frame, string? layer)
{
    try { KeyframeSelectorSafety.Parse(id, frame, layer); }
    catch (ArgumentException) { return; }
    throw new Exception($"Unexpectedly accepted selector id={id} frame={frame} layer={layer}");
}

var byId = KeyframeSelectorSafety.Parse("native:123", null, null);
Check(byId.itemId == "native:123" && byId.frame == -1 && byId.layer == -1,
    "native item_id must remain authoritative");
Check(KeyframeSelectorSafety.Parse("native:123", "bad", "bad").itemId == "native:123",
    "legacy coordinate hints must not change item_id selection");
var byCoords = KeyframeSelectorSafety.Parse(null, "123", "7");
Check(byCoords.itemId == "" && byCoords.frame == 123 && byCoords.layer == 7,
    "complete coordinates must be parsed exactly");
Check(KeyframeSelectorSafety.Parse(null, "0", "0").frame == 0,
    "explicit origin remains valid");
Reject(null, null, null);
Reject(null, "1", null);
Reject(null, null, "2");
Reject(null, "not-a-number", "0");
Reject(null, "0", "not-a-number");
Reject(null, "-1", "0");
Reject(null, "0", "-1");
Reject(null, "2147483648", "0");
Reject(null, "0", "2147483648");
Reject(null, " 1", "0");
Reject(null, "1 ", "0");
Reject("  ", null, null);
Reject("native:\u202e123", null, null);
Reject(new string('x', 257), null, null);
var first = new object();
Check(!KeyframeSelectorSafety.IsAmbiguousMatch(null, first),
    "first match is not ambiguous");
Check(!KeyframeSelectorSafety.IsAmbiguousMatch(first, first),
    "repeated reference is not a distinct timeline item");
Check(KeyframeSelectorSafety.IsAmbiguousMatch(first, new object()),
    "distinct timeline items at the same coordinates must be ambiguous");
Check(KeyframeSelectorSafety.AbsoluteFrame(int.MaxValue - 1, 100) == (long)int.MaxValue + 99,
    "absolute frame arithmetic must not overflow int32");
// Exercise the complete coordinate-selection path, not only IsAmbiguousMatch.
// A previous early break in LocateTimelineItem made the ambiguity guard dead code.
static (object? item, bool ambiguous) SelectAt(
    int frame, int layer, params (object? item, int frame, int layer)[] entries)
    => KeyframeSelectorSafety.FindUniqueCoordinateItem(
        entries, frame, layer, entry =>
        {
            var value = (ValueTuple<object?, int, int>)entry;
            return (value.Item1, value.Item2, value.Item3);
        });

var second = new object();
var unique = SelectAt(15, 4, (second, 14, 4), (first, 15, 4), (second, 15, 5));
Check(ReferenceEquals(unique.item, first) && !unique.ambiguous,
    "one matching item must be selected even if it is not the first timeline item");
var overlap = SelectAt(15, 4, (first, 15, 4), (second, 15, 4));
Check(overlap.item == null && overlap.ambiguous,
    "two distinct items at identical coordinates must be rejected");
var lateOverlap = SelectAt(15, 4, (first, 15, 4), (second, 1, 4),
    (first, 15, 4), (second, 15, 4));
Check(lateOverlap.item == null && lateOverlap.ambiguous,
    "a duplicate discovered late in enumeration must not be silently ignored");
var repeated = SelectAt(15, 4, (first, 15, 4), (first, 15, 4));
Check(ReferenceEquals(repeated.item, first) && !repeated.ambiguous,
    "repeated wrappers for the same item reference must not be ambiguous");
var empty = SelectAt(15, 4, (second, 16, 4), (null, 15, 4));
Check(empty.item == null && !empty.ambiguous,
    "no matching non-null item must remain not found");
var count = 0;
var inspected = KeyframeSelectorSafety.FindUniqueCoordinateItem(
    new object[] { first, second, first }, 15, 4, entry =>
    {
        count++;
        return (entry, 15, 4);
    });
Check(inspected.ambiguous && count == 2,
    "selection must inspect beyond the first match and stop after proving ambiguity");

// Verify the actual mutation result, not just whether a reflected method
// returned normally. Native YMM4 methods can silently ignore a request.
static bool Verified(string action, int at, double? requested,
    int[] frames, double[] values, double? fallback = null)
    => KeyframeMutationVerification.Confirm(action, at, requested, frames, values, fallback);

Check(KeyframeMutationVerification.IsInItemRange(0, 30), "first frame is in range");
Check(KeyframeMutationVerification.IsInItemRange(29, 30), "last visible frame is in range");
Check(!KeyframeMutationVerification.IsInItemRange(30, 30), "end-exclusive frame must be rejected");
Check(!KeyframeMutationVerification.IsInItemRange(-1, 30), "negative frame must be rejected");
Check(!KeyframeMutationVerification.IsInItemRange(0, 0), "unknown item duration must fail closed");
Check(Verified("set", 0, 1.25, Array.Empty<int>(), new[] { 1.25 }),
    "default-only animation must confirm a changed starting value");
Check(Verified("set", 0, 1.25, Array.Empty<int>(), Array.Empty<double>(), 1.25),
    "default-only host property without Values must remain supported");
Check(!Verified("set", 0, 1.25, Array.Empty<int>(), Array.Empty<double>(), 2.0),
    "a no-op native setter must not claim success");
Check(!Verified("set", 10, 1.25, Array.Empty<int>(), new[] { 1.25 }),
    "native add with no frame must fail readback");
Check(Verified("set", 10, 2.5, new[] { 10 }, new[] { 1.0, 2.5 }),
    "implicit start + inserted frame must confirm the correct value");
Check(Verified("set", 0, 1.0, new[] { 10 }, new[] { 1.0, 2.5 }),
    "implicit start frame zero must be readable");
Check(Verified("set", 10, 2.5, new[] { 0, 10 }, new[] { 1.0, 2.5 }),
    "explicit start layout must be readable");
Check(!Verified("set", 10, 2.5, new[] { 10 }, new[] { 1.0, 3.0 }),
    "a wrong value must fail even when the frame exists");
Check(!Verified("set", 10, 2.5, new[] { 10 }, new[] { 1.0 }),
    "partial native insertion without a new value must fail");
Check(!Verified("set", 10, 2.5, new[] { 10, 10 }, new[] { 1.0, 2.5 }),
    "duplicate frame indices must not be acknowledged");
Check(Verified("set", 10, 1.25, new[] { 10 }, new[] { 1.0, (double)(float)1.25 }),
    "float-backed animation values must be accepted");
Check(!Verified("set", 10, double.NaN, new[] { 10 }, new[] { 1.0, 1.25 }),
    "non-finite requested value must fail");
Check(KeyframeMutationVerification.HasObservableChange(
        new[] { 0 }, new[] { 1.0 }, new[] { 0, 10 }, new[] { 1.0 }),
    "partial frame-only insertion must invalidate optimistic revisions");
Check(KeyframeMutationVerification.HasObservableChange(
        new[] { 0 }, new[] { 1.0 }, new[] { 0 }, new[] { 2.0 }),
    "failed native setter changing a value must invalidate revisions");
Check(!KeyframeMutationVerification.HasObservableChange(
        new[] { 0 }, new[] { 1.0 }, new[] { 0 }, new[] { 1.0 }),
    "unchanged native failures must not spuriously advance revisions");
// The requested key can be correct even when the host corrupts other keys.
static bool Preserved(string action, int at, int[] beforeFrames, double[] beforeValues,
    int[] afterFrames, double[] afterValues)
    => KeyframeMutationVerification.PreservesUnrelatedKeys(
        action, at, beforeFrames, beforeValues, afterFrames, afterValues);
Check(Preserved("set", 10, Array.Empty<int>(), new[] { 1.0 },
        new[] { 10 }, new[] { 1.0, 2.5 }),
    "new key insertion must preserve implicit base value");
var defaultOnlyHost = new { DefaultValue = 1.25 };
double standaloneStart = KeyframeMutationVerification.ReadRequiredDefaultValue(defaultOnlyHost);
static bool FirstKeyPreservesStart(int[] frames, double[] values, double? start)
    => KeyframeMutationVerification.Confirm("set", 10, 2.5, frames, values, null) &&
        KeyframeMutationVerification.PreservesUnrelatedKeys("set", 10,
            Array.Empty<int>(), Array.Empty<double>(), frames, values, standaloneStartBefore: start);
Check(standaloneStart == 1.25 &&
      FirstKeyPreservesStart(new[] { 10 }, new[] { 1.25, 2.5 }, standaloneStart),
    "first insertion may move the standalone default into the implicit start slot");
Check(FirstKeyPreservesStart(new[] { 0, 10 }, new[] { 1.25, 2.5 }, standaloneStart),
    "first insertion may represent the original default as an explicit zero key");
Check(!FirstKeyPreservesStart(new[] { 10 }, new[] { 9.0, 2.5 }, standaloneStart),
    "correct target value cannot hide a changed starting value");
Check(!FirstKeyPreservesStart(new[] { 10 }, new[] { 2.5 }, standaloneStart),
    "correct target value cannot hide a missing starting value");
Check(!FirstKeyPreservesStart(new[] { 10 }, new[] { 2.5 }, null),
    "first insertion cannot verify an unreadable original start value");
Check(!FirstKeyPreservesStart(new[] { 10 }, new[] { 1.25, 2.5 }, double.NaN),
    "a non-finite snapshot cannot verify the materialized start");
Check(Preserved("set", 0, Array.Empty<int>(), Array.Empty<double>(), new[] { 0 }, new[] { 2.5 }),
    "setting frame zero can directly provide a new start value");
Check(!FirstKeyPreservesStart(new[] { 10, 20 }, new[] { 1.25, 2.5, 3.5 }, standaloneStart),
    "correct first key and start cannot hide an unrelated added key");
Check(Preserved("set", 10, new[] { 0, 10, 20 }, new[] { 1.0, 2.0, 3.0 },
        new[] { 0, 10, 20 }, new[] { 1.0, 2.5, 3.0 }),
    "editing a key may change only the requested value");
Check(Preserved("remove", 10, new[] { 0, 10, 20 }, new[] { 1.0, 2.0, 3.0 },
        new[] { 0, 20 }, new[] { 1.0, 3.0 }),
    "removal must preserve other explicit key values");
Check(Preserved("remove", 10, new[] { 10, 20 }, new[] { 1.0, 2.0, 3.0 },
        new[] { 20 }, new[] { 1.0, 3.0 }),
    "removal must preserve implicit start value");
Check(!Preserved("set", 10, new[] { 0, 10 }, new[] { 1.0, 2.0 },
        new[] { 0, 10 }, new[] { 99.0, 2.5 }),
    "native success must not overwrite a different key");
Check(!Preserved("remove", 10, new[] { 0, 10, 20 }, new[] { 1.0, 2.0, 3.0 },
        new[] { 0 }, new[] { 1.0 }),
    "native removal must not delete an unrelated key");
Check(!Preserved("set", 10, new[] { 0 }, new[] { 1.0 },
        new[] { 0, 10, 20 }, new[] { 1.0, 2.5, 9.0 }),
    "native insertion must not introduce unrelated keys");
Check(!Preserved("set", 10, new[] { 0 }, new[] { 1.0 },
        new[] { 0, 10 }, new[] { 1.0 }),
    "a frame-only partial insertion must fail preservation");
Check(!Preserved("set", 10, new[] { 0 }, new[] { 1.0 },
        new[] { 0, 10, 10 }, new[] { 1.0, 2.5, 2.5 }),
    "duplicate frame layout must fail preservation");
Check(!Preserved("set", 10, new[] { 0 }, new[] { 1.0 },
        new[] { 0, 10 }, new[] { 0.5, 1.0, 2.5 }),
    "implicit start combined with explicit zero must fail as ambiguous");
Check(Preserved("set", 10, new[] { 20 }, new[] { 1.0, 3.0 },
        new[] { 0, 10, 20 }, new[] { 1.0, 2.5, 3.0 }),
    "logical values may survive a change from implicit to explicit start layout");
Check(Preserved("clear", 0, new[] { 0, 10 }, new[] { 1.0, 2.5 },
        Array.Empty<int>(), Array.Empty<double>()),
    "clear intentionally removes all unrelated keys");
Check(Preserved("clear", 0, new[] { 10, 20 }, new[] { 1.0, 2.5, 4.0 },
        Array.Empty<int>(), new[] { 1.0 }),
    "clear must accept the original implicit start value");
Check(!Preserved("clear", 0, new[] { 10, 20 }, new[] { 1.0, 2.5, 4.0 },
        Array.Empty<int>(), new[] { 0.0 }),
    "clear must reject a changed implicit start value");
Check(!Preserved("clear", 0, new[] { 10 }, new[] { 1.0, 2.5 },
        Array.Empty<int>(), Array.Empty<double>()),
    "clear must reject a disappeared implicit start value");
Check(KeyframeMutationVerification.PreservesUnrelatedKeys("clear", 0,
        new[] { 10 }, new[] { 1.0, 2.5 }, Array.Empty<int>(), Array.Empty<double>(), defaultAfter: 1.0),
    "clear may expose the same implicit start via the default property");
Check(!KeyframeMutationVerification.PreservesUnrelatedKeys("clear", 0,
        new[] { 10 }, new[] { 1.0, 2.5 }, Array.Empty<int>(), Array.Empty<double>(), defaultAfter: 0.0),
    "clear must reject a changed default property");
Check(KeyframeMutationVerification.PreservesUnrelatedKeys("remove", 10,
        new[] { 10 }, new[] { 1.0, 2.5 }, Array.Empty<int>(), Array.Empty<double>(), defaultAfter: 1.0),
    "removing the last key may expose the same implicit start via the default property");
Check(!KeyframeMutationVerification.PreservesUnrelatedKeys("remove", 10,
        new[] { 10 }, new[] { 1.0, 2.5 }, Array.Empty<int>(), Array.Empty<double>(), defaultAfter: 0.0),
    "removing the last key must reject a changed default property");
Check(!Preserved("remove", 10, new[] { 10 }, new[] { 1.0, 2.5 },
        Array.Empty<int>(), Array.Empty<double>()),
    "removing the last key must reject a missing default property");
Check(!KeyframeMutationVerification.PreservesUnrelatedKeys("remove", 10,
        new[] { 10, 20 }, new[] { 1.0, 2.5, 3.0 }, new[] { 20 }, new[] { 3.0 }, defaultAfter: 1.0),
    "the standalone default must not hide a missing start in an animated layout");
Check(!KeyframeMutationVerification.PreservesUnrelatedKeys("remove", 10,
        new[] { 10, 20 }, new[] { 1.0, 2.5, 3.0 }, Array.Empty<int>(), Array.Empty<double>(), defaultAfter: 1.0),
    "preserving the default must not hide the removal of another key");
Check(!KeyframeMutationVerification.RequiresMutation("clear", 0, Array.Empty<int>()),
    "clearing an animation without explicit keys must leave its default untouched");
Check(!KeyframeMutationVerification.RequiresMutation("remove", 0, new[] { 10 }),
    "an implicit start value must not be passed to the native key removal method");
Check(!KeyframeMutationVerification.RequiresMutation("remove", 12, new[] { 10 }),
    "removing an absent frame must not call a native mutator");
Check(KeyframeMutationVerification.RequiresMutation("remove", 0, new[] { 0, 10 }) &&
      KeyframeMutationVerification.RequiresMutation("remove", 10, new[] { 10 }) &&
      KeyframeMutationVerification.RequiresMutation("clear", 0, new[] { 10 }) &&
      KeyframeMutationVerification.RequiresMutation("set", 0, Array.Empty<int>()),
    "explicit keys and edits to the default must still reach mutation");
Check(Verified("remove", 10, null, new[] { 0 }, new[] { 1.0 }),
    "native removal must confirm frame absence");
Check(!Verified("remove", 10, null, new[] { 0, 10 }, new[] { 1.0, 2.5 }),
    "native no-op removal must fail");
Check(!Verified("remove", 10, null, new[] { 0 }, new[] { 1.0, 2.5, 3.0 }),
    "native remove that leaves orphaned values must fail");
Check(!Verified("remove", 10, null, new[] { 0 }, new[] { 1.0, 2.5 }),
    "an implicit start value plus an explicit frame zero is ambiguous after removal");
Check(Verified("remove", 10, null, new[] { 20 }, new[] { 1.0, 3.0 }),
    "native removal may preserve a valid implicit start and another key");
Check(Verified("clear", 0, null, Array.Empty<int>(), new[] { 1.0 }),
    "cleared frames may retain the base value");
Check(Verified("clear", 0, null, Array.Empty<int>(), Array.Empty<double>()),
    "cleared frames may remove all values");
Check(!Verified("clear", 0, null, Array.Empty<int>(), new[] { 1.0, 2.5 }),
    "native clear leaving orphaned values must fail");
Check(!Verified("clear", 0, null, new[] { 10 }, new[] { 1.0, 2.5 }),
    "native clear leaving frames must fail");

// The GET inventory must not report broken frame/value layouts as valid.
// Strict inventory fails closed; best-effort inventory skips that property.
Check(KeyframeMutationVerification.HasReadableLayout(
        Array.Empty<int>(), Array.Empty<double>()),
    "a default-only animation without a Values array is readable");
Check(KeyframeMutationVerification.HasReadableLayout(
        new[] { 10, 20 }, new[] { 1.0, 2.0, 3.0 }),
    "implicit start value with two explicit frames is readable");
Check(KeyframeMutationVerification.HasReadableLayout(
        new[] { 0, 10 }, new[] { 1.0, 2.0 }),
    "explicit frame zero with aligned values is readable");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 10, 20 }, new[] { 1.0 }),
    "truncated host Values must not pass inventory readback");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 10 }, new[] { 1.0, 2.0, 3.0 }),
    "orphaned host Values must not pass inventory readback");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 10, 10 }, new[] { 1.0, 2.0 }),
    "duplicate host Frames must not pass inventory readback");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 20, 10 }, new[] { 2.0, 1.0 }),
    "out-of-order host Frames must not be advertised as a valid animation");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 20, 10 }, new[] { 1.0, 2.0, 3.0 }),
    "implicit-start host layout must still require sorted Frames");
Check(!Verified("set", 10, 1.0, new[] { 20, 10 },
        new[] { 2.0, 1.0 }),
    "a native setter must not report success with reordered keyframes");
Check(!Verified("remove", 30, null, new[] { 20, 10 },
        new[] { 2.0, 1.0 }),
    "a native remover must not report success with reordered keyframes");
Check(!Verified("clear", 0, null, new[] { 10, 5 },
        new[] { 2.0, 1.0 }),
    "a native clear must not report success with malformed remaining frames");
Check(!Preserved("set", 10, new[] { 20, 10 }, new[] { 2.0, 1.0 },
        new[] { 10, 20 }, new[] { 1.0, 2.0 }),
    "a malformed pre-edit layout must never be accepted as preserved");
Check(!Preserved("set", 10, new[] { 10, 20 }, new[] { 1.0, 2.0 },
        new[] { 20, 10 }, new[] { 2.0, 1.0 }),
    "a reordered post-edit layout must not be accepted as preserved");

Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 0, 10 }, new[] { 1.0, 2.0, 3.0 }),
    "implicit start and explicit frame zero cannot coexist unambiguously");
Check(!KeyframeMutationVerification.HasReadableLayout(
        new[] { 10 }, new[] { double.NaN, 2.0 }),
    "non-finite host values must not pass inventory readback");

// Host reflection readback must never silently discard malformed entries.
// Previously ReadFrameList/ReadValueList skipped them, which could make a
// partially corrupted native animation look like a successful edit.
static void RejectObserved(Action read, string reason)
{
    try { read(); }
    catch (InvalidOperationException) { return; }
    throw new Exception("Unsafe keyframe readback was accepted: " + reason);
}
RejectObserved(() => KeyframeMutationVerification.ReadRequiredDefaultValue(new { Frames = Array.Empty<int>() }),
    "an absent default cannot authorize first insertion");
RejectObserved(() => KeyframeMutationVerification.ReadRequiredDefaultValue(new { DefaultValue = "unreadable" }),
    "a malformed default cannot authorize first insertion");
RejectObserved(() => KeyframeMutationVerification.ReadRequiredDefaultValue(new { DefaultValue = double.PositiveInfinity }),
    "a non-finite default cannot authorize first insertion");
var observedFrames = KeyframeMutationVerification.ParseObservedFrames(new object[] { 0, 12 });
Check(observedFrames.SequenceEqual(new[] { 0, 12 }),
    "valid host frames must preserve their order and count");
var observedValues = KeyframeMutationVerification.ParseObservedValues(
    new object[] { new { Value = 1.25 }, new { Value = 2.5 } },
    entry => entry.GetType().GetProperty("Value")?.GetValue(entry));
Check(observedValues.SequenceEqual(new[] { 1.25, 2.5 }),
    "wrapped host values must preserve their order and count");
RejectObserved(() => KeyframeMutationVerification.ParseObservedFrames(
    new object?[] { 0, null, 12 }), "null frame must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedFrames(
    new object[] { 0, "not-a-frame", 12 }), "malformed frame must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedFrames(
    new object[] { 0, -1, 12 }), "negative frame must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedValues(
    new object?[] { 1.0, null, 2.0 }, entry => entry),
    "null value must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedValues(
    new object[] { 1.0, "invalid", 2.0 }, entry => entry),
    "malformed value must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedValues(
    new object[] { 1.0, double.NaN, 2.0 }, entry => entry),
    "NaN value must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedValues(
    new object[] { 1.0, double.PositiveInfinity, 2.0 }, entry => entry),
    "infinite value must not disappear");
RejectObserved(() => KeyframeMutationVerification.ParseObservedValues(
    new object[] { 1.0 }, entry => null),
    "unreadable wrapped value must not disappear");

Console.WriteLine("Keyframe selector and mutation readback safety tests passed");


sealed class UnreadableVolumeAnimation
{
    public int[] Frames => Array.Empty<int>();
    public double DefaultValue => 100.0;
    public double[] Values => throw new InvalidOperationException("host Volume values unavailable");
}
