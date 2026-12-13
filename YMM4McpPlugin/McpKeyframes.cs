using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;

namespace YMM4McpPlugin
{
    public partial class McpHttpServer
    {
        private static readonly string[] KeyframeMethodNames = { "AddKeyFrame", "AddKeyframe", "SetKeyFrame", "ChangeKeyFrame" };
        private static readonly string[] KeyframeRemoveNames = { "RemoveKeyFrame", "RemoveKeyframe" };

        private object GetItemKeyframes(HttpListenerRequest req)
        {
            (string itemId, int tf, int tl) selector;
            try
            {
                selector = KeyframeSelectorSafety.Parse(
                    req.QueryString["item_id"], req.QueryString["frame"], req.QueryString["layer"]);
            }
            catch (ArgumentException ex)
            {
                return Failure("ITEM_SELECTOR_INVALID", ex.Message);
            }
            var (itemId, tf, tl) = selector;
            string prop = req.QueryString["prop"] ?? "";
            bool includeDuckingInventory = prop == "Volume"
                && req.QueryString["include_ducking_inventory"] == "1";
            return Application.Current.Dispatcher.Invoke(() =>
            {
                var vm = GetMainViewModel();
                var tvm = vm == null ? null : GetPropObj(vm, "ActiveTimelineViewModel");
                var timelineId = tvm == null ? null : GetTimelineId(GetTimelineModel(tvm));
                var located = LocateTimelineItem(itemId, tf, tl);
                if (located.error != null) return located.error;
                var item = located.item!;
                var identity = GetItemIdentity(item);
                // The opt-in live smoke test must never certify a partial
                // inventory as complete when a YMM4 property getter fails.
                bool strictInventory = string.IsNullOrWhiteSpace(prop)
                    && req.QueryString["strict_inventory"] == "1";
                IEnumerable<string> properties;
                try
                {
                    properties = string.IsNullOrWhiteSpace(prop)
                        ? strictInventory ? ListAnimatablePropertiesStrict(item) : ListAnimatableProperties(item)
                        : new[] { prop };
                }
                catch (Exception)
                {
                    return Failure("ANIMATION_INVENTORY_INCOMPLETE",
                        "アニメーション一覧の取得に失敗しました。実機検証を中断してください");
                }
                var animations = new List<object>();
                var names = new List<string>();
                foreach (var name in properties)
                {
                    try
                    {
                        var anim = ResolveAnimation(item, name);
                        if (anim == null)
                        {
                            if (!string.IsNullOrWhiteSpace(prop))
                                return Failure("KEYFRAME_UNSUPPORTED",
                                    "プロパティ '" + name + "' はAnimationではありません");
                            if (strictInventory)
                                return Failure("ANIMATION_INVENTORY_INCOMPLETE",
                                    "アニメーション " + name + " を再取得できませんでした");
                            continue;
                        }
                        // Read before advertising the property: an unreadable
                        // animation must never appear in the returned inventory.
                        var keyframes = ReadKeyframes(anim, located.frame);
                        names.Add(name);
                        animations.Add(new
                        {
                            prop = name,
                            type = anim.GetType().Name,
                            keyframes
                        });
                    }
                    catch (Exception)
                    {
                        // Best-effort inventory remains usable when one host
                        // property is broken. Explicit and strict reads must
                        // instead fail closed rather than hide that corruption.
                        if (strictInventory || !string.IsNullOrWhiteSpace(prop))
                            return Failure("ANIMATION_INVENTORY_INCOMPLETE",
                                "アニメーション " + name + " の読取に失敗しました");
                        continue;
                    }
                }
                // Capture the Volume curve and voice timing in the same UI callback.
                // GetTimelineItems uses Dispatcher.Invoke at Send priority,
                // which runs inline when already on the dispatcher thread.
                var duckingInventory = includeDuckingInventory ? GetTimelineItems() : null;
                return (object)new
                {
                    success = true,
                    project_path = prop == "Volume" ? CurrentProjectPath() : null,
                    ducking_inventory = duckingInventory,
                    item_id = identity.id,
                    revision = GetItemRevision(item),
                    identity_persistent = identity.persistent,
                    supports_tachie_voice_anchor = true,
                    frame = located.frame,
                    layer = located.layer,
                    timeline_id = vm != null && tvm != null && timelineId != null &&
                        IsCurrentTimeline(vm, tvm, timelineId) ? timelineId : null,
                    properties = names,
                    inventory_complete = strictInventory,
                    supports_expected_timeline_id = true,
                    animations
                };
            });
        }

        private async Task<object> SetItemKeyframe(HttpListenerRequest req)
        {
            var body = await ReadBody(req);
            int tf = GetInt(body, "frame", -1);
            int tl = GetInt(body, "layer", -1);
            string itemId = GetStr(body, "item_id", "");
            string expectedRevision = GetStr(body, "expected_revision", "");
            string? expectedTimelineId = GetExpectedTimelineId(body);
            if (expectedRevision.Length > 0 && itemId.Length == 0)
                return Failure("REVISION_REQUIRES_ITEM_ID", "expected_revision を使う場合は item_id も指定してください");
            if (expectedTimelineId != null && itemId.Length == 0)
                return Failure("TIMELINE_REQUIRES_ITEM_ID", "expected_timeline_id を使う場合は item_id も指定してください");
            TimelineInputValidation.RequireItemTarget(body);
            string prop = GetStr(body, "prop", "");
            string? voiceItemId = null;
            int expectedVoiceFrame = -1;
            if (string.Equals(GetStr(body, "action", ""), "set_tachie_voice_checked", StringComparison.OrdinalIgnoreCase))
            {
                voiceItemId = GetStr(body, "expected_voice_item_id", "");
                expectedVoiceFrame = NonNegative(body, "expected_voice_frame", -1);
                if (prop is not ("X" or "Y") || string.IsNullOrWhiteSpace(itemId) ||
                    string.IsNullOrWhiteSpace(expectedRevision) || expectedTimelineId == null ||
                    string.IsNullOrWhiteSpace(voiceItemId) || voiceItemId.Length > 1024 || expectedVoiceFrame < 0)
                    throw new ArgumentException("set_tachie_voice_checked requires an axis, item, revision, timeline and voice anchor");
                body["action"] = JsonSerializer.SerializeToElement("set");
            }
            if (string.IsNullOrWhiteSpace(prop)) throw new ArgumentException("prop is required");
            string action = GetStr(body, "action", "set").ToLowerInvariant();
            DuckingVoiceGuard? voiceGuard = null;
            string? expectedDuckingProject = null;
            double? expectedBaseVolume = null;
            string? expectedVolumeRevision = null;
            if (action == "set_ducking_checked")
            {
                if (prop != "Volume" || itemId.Length == 0 || string.IsNullOrWhiteSpace(expectedRevision) ||
                    expectedTimelineId == null || !body.TryGetValue("expected_ducking_voices", out var voices))
                    throw new ArgumentException("set_ducking_checked requires Volume, item_id, revisions, timeline and voice timing");
                expectedDuckingProject = GetStr(body, "expected_project_path", "");
                if (expectedDuckingProject.Length > 4096 ||
                    !System.IO.Path.IsPathFullyQualified(expectedDuckingProject))
                    throw new ArgumentException("set_ducking_checked requires an absolute expected_project_path");
                voiceGuard = DuckingVoiceGuard.Parse(voices);
                if (body.TryGetValue("expected_base_volume", out var baseline))
                {
                    if (baseline.ValueKind != JsonValueKind.Number || !baseline.TryGetDouble(out double volume) ||
                        !double.IsFinite(volume) || volume <= 0)
                        throw new ArgumentException("expected_base_volume must be a positive finite number");
                    expectedBaseVolume = volume;
                }
                if (body.ContainsKey("expected_volume_revision"))
                {
                    expectedVolumeRevision = GetStr(body, "expected_volume_revision", "");
                    if (expectedVolumeRevision.Length != 64 ||
                        !expectedVolumeRevision.All(c => c is >= '0' and <= '9' or >= 'a' and <= 'f'))
                        throw new ArgumentException("expected_volume_revision must be a lowercase SHA-256 hex digest");
                }
                if (expectedBaseVolume.HasValue == (expectedVolumeRevision != null))
                    throw new ArgumentException("set_ducking_checked requires exactly one of expected_base_volume or expected_volume_revision");
                action = "set";
            }
            if (action is not ("set" or "remove" or "clear"))
                throw new ArgumentException("action must be set, remove, or clear");
            int relativeFrame = body.ContainsKey("at") ? NonNegative(body, "at")
                : body.ContainsKey("keyframe") ? NonNegative(body, "keyframe") : 0;
            double? value = action == "set" ? GetDouble(body, "value", double.NaN) : null;
            if (action == "set" && (value is null || !double.IsFinite(value.Value)))
                throw new ArgumentException("value must be a finite number");
            return Application.Current.Dispatcher.Invoke(() =>
            {
                if (expectedTimelineId != null)
                {
                    // Keep the check in the same dispatcher operation as
                    // item selection and the native keyframe write.
                    var activeVm = GetMainViewModel();
                    var activeTimeline = activeVm == null ? null : GetPropObj(activeVm, "ActiveTimelineViewModel");
                    if (activeVm == null || activeTimeline == null ||
                        !IsCurrentTimeline(activeVm, activeTimeline, expectedTimelineId))
                        return Failure("KEYFRAME_TIMELINE_CHANGED", "キーフレーム編集対象のタイムラインが切り替わりました");
                }
                var located = LocateTimelineItem(itemId, tf, tl);
                if (located.error != null) return located.error;
                var item = located.item!;
                if (expectedDuckingProject != null &&
                    !EditCheckpointSafety.SameProject(expectedDuckingProject, CurrentProjectPath()))
                    return Failure("BGM_DUCKING_PROJECT_CONFLICT",
                        "バックアップ作成前と現在のプロジェクトが異なるため、打刻を中止しました");
                var conflict = RevisionConflict(item, expectedRevision);
                if (conflict != null) return conflict;
                var anim = ResolveAnimation(item, prop);
                if (anim == null)
                    return Failure("KEYFRAME_UNSUPPORTED", "プロパティ '" + prop + "' はAnimationではありません");

                if (voiceItemId != null)
                {
                    // Reuse the live selector so an ambiguous or missing voice never authorizes a write.
                    var voice = LocateTimelineItem(voiceItemId, -1, -1).item;
                    if (voice == null || voice.GetType().Name != "VoiceItem" ||
                        GetPropObj(voice, "Frame") is not int voiceFrame || voiceFrame != expectedVoiceFrame)
                        return Failure("TACHIE_VOICE_TIMING_CHANGED", "セリフの開始位置が変わったか確認できないため打刻を中止しました");
                }

                // Do not create a key beyond the item's visible duration.
                // The host can otherwise accept a frame which will not survive
                // a project save/reload or which targets another time span.
                if (action == "set" && !KeyframeMutationVerification.IsInItemRange(
                        relativeFrame, ReadItemInfo(item).length))
                    return Failure("KEYFRAME_OUT_OF_RANGE",
                        "キーフレーム位置がアイテムの長さの範囲外です。0以上、Length未満を指定してください");

                // KeyFrames belongs to the timeline item and is shared across
                // its animations.  Bind a detached Animation before adding a
                // nonzero keyframe; do not replace an existing binding.
                // Remove, clear and even a set at frame zero can mutate a
                // shared collection. Reject cross-item bindings for every action.
                if (KeyframeHostBinding.HasConflictingBinding(item, anim))
                    return Failure("KEYFRAME_BINDING_CONFLICT",
                        "Animationが別のアイテムのKeyFramesに接続されています。誤ったアイテムを変更しないため処理を中止しました");
                // Capture observable state before invoking reflection-based
                // native methods. They can partially mutate then return false.
                List<int> framesBefore;
                List<double> valuesBefore;
                double? standaloneStartBefore;
                try
                {
                    framesBefore = KeyframeMutationVerification.ReadFrames(anim);
                    valuesBefore = KeyframeMutationVerification.ReadValues(anim);
                    standaloneStartBefore = action == "set" && relativeFrame > 0 &&
                        framesBefore.Count == 0 && valuesBefore.Count == 0
                        ? KeyframeMutationVerification.ReadRequiredDefaultValue(anim) : null;
                }
                catch (Exception)
                {
                    // No native edit has started. Never mutate an animation
                    // whose initial state cannot be represented faithfully.
                    return Failure(voiceGuard != null ? "BGM_DUCKING_GUARD_UNAVAILABLE" : "KEYFRAME_READBACK_INVALID",
                        "変更前のAnimationのFrames、Values、または開始値を読み取れないため、編集せず中止しました");
                }
                // Reject an already malformed or unordered host layout before
                // binding a detached animation or calling a native mutation.
                if (!KeyframeMutationVerification.HasReadableLayout(
                        framesBefore, valuesBefore))
                    return Failure("KEYFRAME_READBACK_INVALID",
                        "変更前のFrames/Valuesの順序または対応関係が不正です。編集せず中止しました");
                // Compare the planning inputs and mutate in this one
                // dispatcher callback. Other UI edits cannot interleave.
                if (voiceGuard != null)
                {
                    try
                    {
                        var bgm = ReadItemInfo(item);
                        if (!voiceGuard.MatchesBgmRange(bgm.frame, bgm.length))
                            return Failure("BGM_DUCKING_VOICE_CONFLICT", "BGMの位置または長さが変更されています");
                        if (!voiceGuard.Matches(ReadDuckingVoiceTiming(voiceGuard)))
                            return Failure("BGM_DUCKING_VOICE_CONFLICT", "発話の位置、長さ、または対象が変更されています");
                        if (!DuckingVoiceGuard.CanWriteVolumeAt(relativeFrame, expectedBaseVolume,
                                expectedVolumeRevision, framesBefore, valuesBefore, valuesBefore.Count == 0
                                    ? KeyframeMutationVerification.ReadDefaultValue(anim) : null))
                            return Failure("BGM_DUCKING_VOLUME_CONFLICT", "基準音量またはVolumeキーフレームが変更されています");
                    }
                    catch (Exception)
                    {
                        return Failure("BGM_DUCKING_GUARD_UNAVAILABLE", "編集直前の発話または音量を確認できませんでした");
                    }
                }
                if (action == "set" && !KeyframeHostBinding.CanSetAt(item, anim, relativeFrame))
                    return Failure("KEYFRAME_BINDING_UNAVAILABLE",
                        "Animationをアイテムの共有KeyFramesに接続できませんでした。未接続のキーを追加しないため処理を中止しました");
                // A native clear or remove can reset the animation's base
                // value even when there is no explicit key to delete.
                bool editRequired = KeyframeMutationVerification.RequiresMutation(action, relativeFrame, framesBefore);
                bool changed;
                List<int> framesAfter;
                List<double> valuesAfter;
                double? defaultAfter;
                try
                {
                    changed = !editRequired || (action switch
                    {
                        "clear" => ClearKeyframes(anim),
                        "remove" => RemoveKeyframe(anim, relativeFrame),
                        _ => UpsertKeyframe(anim, relativeFrame, value!.Value, standaloneStartBefore)
                    });
                    // Both readbacks must succeed before a native result is trusted.
                    framesAfter = KeyframeMutationVerification.ReadFrames(anim);
                    valuesAfter = KeyframeMutationVerification.ReadValues(anim);
                    // A throwing default getter must invalidate the revision
                    // too: it executes after the host has already mutated.
                    // Some hosts expose the surviving start value as a
                    // standalone property rather than as a Values entry.
                    bool readDefault = framesAfter.Count == 0 && valuesAfter.Count == 0 &&
                        (action == "set" ||
                         ((action == "clear" || (action == "remove" && relativeFrame > 0)) &&
                          valuesBefore.Count == framesBefore.Count + 1));
                    defaultAfter = readDefault ? KeyframeMutationVerification.ReadDefaultValue(anim) : null;
                }
                catch (Exception)
                {
                    if (!editRequired)
                        return Failure("KEYFRAME_READBACK_INVALID", "現在のキーフレームを読み取れません");
                    // A native call may have modified the animation before
                    // throwing, or the host may refuse to expose its new state.
                    // Fail closed and invalidate any optimistic revision.
                    MarkItemChanged(item);
                    return Failure("KEYFRAME_PARTIAL_MUTATION",
                        "YMM4の操作または読戻しで例外が発生しました。部分変更の可能性があるため再試行前に状態を確認してください");
                }
                if (!changed)
                {
                    if (KeyframeMutationVerification.HasObservableChange(
                            framesBefore, valuesBefore, framesAfter, valuesAfter) ||
                        (standaloneStartBefore.HasValue && standaloneStartBefore != defaultAfter))
                    {
                        // Even a failed call can have changed the host model.
                        // Invalidate optimistic revisions and require inspection.
                        MarkItemChanged(item);
                        return Failure("KEYFRAME_PARTIAL_MUTATION",
                            "YMM4の操作が失敗しましたが、Animationが部分変更されています。再試行前に状態を確認してください");
                    }
                    return Failure("KEYFRAME_METHOD_UNAVAILABLE", "YMM4のAnimation/KeyFrames APIを呼べませんでした。inspectで署名を確認してください");
                }
                // A reflected native method can return successfully without
                // changing the requested frame/value. Do not acknowledge that
                // as a successful edit. Invalidate stale revisions because the
                // host may have been partially mutated despite the mismatch.
                if (!KeyframeMutationVerification.Confirm(
                        action, relativeFrame, value, framesAfter,
                        valuesAfter, defaultAfter) ||
                    !KeyframeMutationVerification.PreservesUnrelatedKeys(
                        action, relativeFrame, framesBefore, valuesBefore,
                        framesAfter, valuesAfter, defaultAfter, standaloneStartBefore))
                {
                    if (!editRequired)
                        return Failure("KEYFRAME_READBACK_MISMATCH", "現在のキーフレームを確認できません");
                    MarkItemChanged(item);
                    return Failure("KEYFRAME_READBACK_MISMATCH",
                        "YMM4が操作成功を返しましたが、キーフレームの読戻しが一致しません。再試行前にinspectで状態を確認してください");
                }
                List<object> resultKeyframes;
                try
                {
                    // A second host read can fail even after mutation confirmation.
                    // Do not leak an unstructured error or claim edit success.
                    resultKeyframes = ReadKeyframes(anim, located.frame);
                }
                catch (Exception)
                {
                    if (!editRequired)
                        return Failure("KEYFRAME_READBACK_INVALID", "現在のキーフレームを読み取れません");
                    MarkItemChanged(item);
                    return Failure("KEYFRAME_PARTIAL_MUTATION",
                        "編集後の一覧読戻しに失敗しました。変更済みの可能性があるため状態を再確認してください");
                }
                if (editRequired)
                {
                    MarkItemChanged(item);
                    var vm = GetMainViewModel();
                    var model = vm == null ? null : GetMainModel(vm);
                    if (model != null) TryRecordHistory(model);
                }
                var identity = GetItemIdentity(item);
                return (object)new
                {
                    success = true,
                    item_id = identity.id,
                    revision = GetItemRevision(item),
                    identity_persistent = identity.persistent,
                    prop,
                    action,
                    at = relativeFrame,
                    keyframes = resultKeyframes,
                    volume_revision = voiceGuard == null ? null :
                        DuckingVoiceGuard.VolumeRevision(framesAfter, valuesAfter, defaultAfter)
                };
            });
        }

        private static IEnumerable<(string id, int? frame, int? length)> ReadDuckingVoiceTiming(
            DuckingVoiceGuard guard)
        {
            var vm = GetMainViewModel();
            var timeline = vm == null ? null : GetPropObj(vm, "ActiveTimelineViewModel");
            var entries = timeline == null ? null : GetPropEnum(timeline, "Items");
            if (entries == null) throw new InvalidOperationException("Active timeline items are unavailable");

            int count = 0;
            foreach (var entry in entries)
            {
                if (entry == null || ++count > 10000)
                    throw new InvalidOperationException("Active timeline inventory is invalid");
                var item = GetPropObj(entry, "Item") ?? entry;
                if (!string.Equals(item.GetType().Name, "VoiceItem", StringComparison.OrdinalIgnoreCase))
                    continue;
                string id = GetItemIdentity(item).id;
                if (guard.Tracks(id))
                    yield return (id, (GetPropObj(item, "Frame") ?? GetPropObj(entry, "Frame")) as int?,
                        (GetPropObj(item, "Length") ?? GetPropObj(entry, "Length")) as int?);
            }
        }

        private (object? item, int frame, int layer, object? error) LocateTimelineItem(string itemId, int frame, int layer)
        {
            if (itemId.Length == 0 && (frame < 0 || layer < 0))
                return (null, 0, 0, Failure("ITEM_SELECTOR_REQUIRED", "item_id または frame+layer を指定してください"));
            var vm = GetMainViewModel();
            if (vm == null) return (null, 0, 0, Failure("NO_MAIN_VIEW_MODEL", "VM失敗"));
            var tvm = GetPropObj(vm, "ActiveTimelineViewModel");
            if (tvm == null) return (null, 0, 0, Failure("NO_TIMELINE", "TVM失敗"));
            var rawItems = GetPropEnum(tvm, "Items");
            if (rawItems == null) return (null, 0, 0, Failure("ITEMS_UNAVAILABLE", "Items失敗"));
            object? target = null;
            int foundFrame = 0, foundLayer = 0;
            if (itemId.Length > 0)
            {
                target = FindItemById(rawItems, itemId, out bool ambiguous);
                if (ambiguous) return (null, 0, 0, Failure("ITEM_ID_AMBIGUOUS", "item_id が複数のアイテムに一致しました"));
            }
            else
            {
                // Do not stop at the first coordinate match: YMM4 can have
                // multiple overlapping items on the same frame/layer.
                var match = KeyframeSelectorSafety.FindUniqueCoordinateItem(
                    rawItems, frame, layer, iv =>
                    {
                        var info = ReadItemInfo(iv);
                        return (info.item, info.frame, info.layer);
                    });
                if (match.ambiguous)
                    return (null, 0, 0, Failure("ITEM_COORDINATES_AMBIGUOUS",
                        "同じframe/layerに複数のアイテムがあります。item_idで指定してください"));
                target = match.item;
                if (target != null)
                {
                    foundFrame = frame;
                    foundLayer = layer;
                }
            }
            if (target == null)
                return (null, 0, 0, Failure("ITEM_NOT_FOUND", itemId.Length > 0 ? "item_id に一致するアイテムがありません" : $"アイテム未発見 frame={frame} layer={layer}"));
            if (itemId.Length > 0)
            {
                var info = ReadItemInfo(target);
                foundFrame = info.frame;
                foundLayer = info.layer;
            }
            return (target, foundFrame, foundLayer, null);
        }

        private static IEnumerable<string> ListAnimatableProperties(object item)
        {
            return item.GetType().GetProperties(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance)
                .Where(p => p.GetIndexParameters().Length == 0 && IsAnimation(GetPropObj(item, p.Name)))
                .Select(p => p.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(n => n)
                .ToArray();
        }

        // Strict mode is used only by the opt-in destructive smoke test.
        // Unlike GetPropObj, direct reflection does not hide throwing getters.
        // A failure in *any* readable item property aborts the test rather
        // than allowing an unobserved animation to be changed silently.
        private static string[] ListAnimatablePropertiesStrict(object item)
        {
            var names = new List<string>();
            foreach (var property in item.GetType().GetProperties(
                BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance))
            {
                if (property.GetIndexParameters().Length != 0 || property.GetGetMethod(true) == null)
                    continue;
                object? value = property.GetValue(item);
                if (value != null && value.GetType().Name.Contains("ReactiveProperty"))
                {
                    var inner = value.GetType().GetProperty("Value",
                        BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance);
                    if (inner?.GetGetMethod(true) != null)
                        value = inner.GetValue(value);
                }
                if (IsAnimation(value)) names.Add(property.Name);
            }
            return names.Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static object? ResolveAnimation(object item, string prop)
        {
            var value = GetPropObj(item, prop);
            if (value != null && value.GetType().Name.Contains("ReactiveProperty"))
                value = GetPropObj(value, "Value") ?? value;
            return IsAnimation(value) ? value : null;
        }

        private static bool IsAnimation(object? value)
        {
            if (value == null) return false;
            var t = value.GetType();
            if (t.Name == "Animation" || t.Name.Contains("Animation")) return true;
            return GetPropObj(value, "KeyFrames") != null || t.GetMethod("GetValue") != null;
        }

        private static List<object> ReadKeyframes(object anim, int itemStartFrame)
        {
            var frames = KeyframeMutationVerification.ReadFrames(anim);
            var values = KeyframeMutationVerification.ReadValues(anim);
            if (!KeyframeMutationVerification.HasReadableLayout(frames, values))
                throw new InvalidOperationException(
                    "Animation Frames/Values layout is inconsistent");
            var result = new List<object>();
            bool valuesHasStart = values.Count == frames.Count + 1;
            if (frames.Count == 0)
            {
                result.Add(new { at = 0, absolute_frame = itemStartFrame, value = values.Count > 0 ? values[0] : KeyframeMutationVerification.ReadDefaultValue(anim) });
                return result;
            }
            if (valuesHasStart)
                result.Add(new { at = 0, absolute_frame = itemStartFrame, value = (double?)values[0] });
            for (int i = 0; i < frames.Count; i++)
            {
                int at = frames[i];
                if (valuesHasStart && at == 0) continue;
                int valueIndex = valuesHasStart ? i + 1 : i;
                double? value = valueIndex >= 0 && valueIndex < values.Count ? values[valueIndex] : null;
                result.Add(new { at, absolute_frame = KeyframeSelectorSafety.AbsoluteFrame(itemStartFrame, at), value });
            }
            return result;
        }

        private static bool UpsertKeyframe(object anim, int frame, double value, double? standaloneStartBefore)
        {
            var before = KeyframeMutationVerification.ReadFrames(anim);
            var valuesBefore = KeyframeMutationVerification.ReadValues(anim);
            var valueCountBefore = valuesBefore.Count;
            bool isNew = frame > 0 && !before.Contains(frame);
            var keyFrames = GetPropObj(anim, "KeyFrames");

            // A host Add may insert a shared Frame without inserting its
            // AnimationValue. In that state Values.Count == Frames.Count can
            // look like a valid no-implicit-start layout, and TrySetValueAt
            // would overwrite the *original* start value and claim success.
            bool materializesStart = before.Count == 0 && valueCountBefore == 0 && standaloneStartBefore.HasValue;
            bool Complete()
            {
                if (!isNew) return true;
                var currentFrames = KeyframeMutationVerification.ReadFrames(anim);
                var currentValues = KeyframeMutationVerification.ReadValues(anim);
                if (materializesStart)
                    return currentFrames.Contains(frame) && KeyframeMutationVerification.PreservesUnrelatedKeys(
                        "set", frame, before, valuesBefore, currentFrames, currentValues,
                        standaloneStartBefore: standaloneStartBefore);
                return KeyframeInsertionSafety.IsComplete(
                    before, valueCountBefore, currentFrames, currentValues.Count, frame);
            }

            bool UndoIncomplete(bool force = false)
            {
                if (!isNew) return true;
                var currentFrames = KeyframeMutationVerification.ReadFrames(anim);
                if (!force && Complete()) return true;
                // The single-insertion rollback cannot restore a standalone
                // default that has already moved into the keyframe collection.
                if (materializesStart)
                    return currentFrames.Count == 0 && KeyframeMutationVerification.ReadValues(anim).Count == 0
                        && KeyframeMutationVerification.ReadDefaultValue(anim) == standaloneStartBefore;
                if (!currentFrames.Contains(frame))
                    return currentFrames.SequenceEqual(before)
                        && KeyframeMutationVerification.ReadValues(anim).SequenceEqual(valuesBefore);
                int insertedIndex = currentFrames.IndexOf(frame);
                int valueIndex = insertedIndex + valueCountBefore - before.Count;
                if (keyFrames != null)
                    TryInvokeNamed(anim, keyFrames, new[] { "Remove", "RemoveKeyFrame", "RemoveKeyframe" }, frame);
                if (KeyframeMutationVerification.ReadFrames(anim).Contains(frame))
                    TryInvokeNamed(anim, anim, KeyframeRemoveNames, frame);
                // A host Remove may remove the frame but leave the extra
                // AnimationValue. Never retry with misaligned collections.
                if (KeyframeMutationVerification.ReadFrames(anim).Contains(frame)) return false;
                if (KeyframeMutationVerification.ReadValues(anim).Count != valueCountBefore)
                {
                    if (GetPropObj(anim, "Values") is not IList values
                        || !KeyframeInsertionSafety.TryRemoveInsertedValue(
                            values, valueCountBefore, valueIndex))
                        return false;
                }
                // A host may also mutate unrelated values or frames. Stop
                // instead of claiming that a failed edit was rolled back.
                return KeyframeMutationVerification.ReadFrames(anim).SequenceEqual(before)
                    && KeyframeMutationVerification.ReadValues(anim).SequenceEqual(valuesBefore);
            }

            if (TrySetValueAt(anim, frame, value) && Complete()) return true;
            if (TryInvokeNamed(anim, anim, KeyframeMethodNames, frame, value) && Complete()) return true;
            if (!UndoIncomplete()) return false;

            if (!KeyframeMutationVerification.ReadFrames(anim).Contains(frame))
                TryInvokeNamed(anim, anim, KeyframeMethodNames, frame);
            if (Complete() && TrySetValueAt(anim, frame, value)) return true;
            if (!UndoIncomplete(force: true)) return false;

            if (keyFrames != null)
            {
                if (!KeyframeMutationVerification.ReadFrames(anim).Contains(frame))
                    TryInvokeNamed(anim, keyFrames, new[] { "Add", "AddKeyFrame", "Insert" }, frame);
                if (Complete() && TrySetValueAt(anim, frame, value)) return true;
                if (!UndoIncomplete(force: true)) return false;
            }
            // With the original layout restored, the mutable collection
            // fallback inserts the Frame and Value as one logical operation.
            return KeyframeCollectionMutation.TryUpsert(anim, frame, value);
        }

        private static bool RemoveKeyframe(object anim, int frame)
        {
            if (TryInvokeNamed(anim, anim, KeyframeRemoveNames, frame)) return true;
            var keyFrames = GetPropObj(anim, "KeyFrames");
            if (keyFrames != null && TryInvokeNamed(anim, keyFrames, new[] { "Remove", "RemoveKeyFrame" }, frame)) return true;
            return KeyframeCollectionRemoval.TryRemove(anim, frame);
        }

        private static bool ClearKeyframes(object anim)
        {
            // Prefer a single verified transaction over a series of removals.
            // Otherwise a failure halfway through leaves an edited animation.
            if (KeyframeCollectionRemoval.TryClear(anim)) return true;
            var frames = KeyframeMutationVerification.ReadFrames(anim).OrderByDescending(f => f).ToArray();
            bool any = false;
            foreach (var frame in frames)
            {
                if (!RemoveKeyframe(anim, frame))
                {
                    if (any)
                        throw new InvalidOperationException(
                            "Keyframe clear stopped after a partial native removal; inspect the animation before retrying.");
                    return false;
                }
                any = true;
            }
            if (KeyframeMutationVerification.ReadFrames(anim).Count != 0)
                throw new InvalidOperationException(
                    "Native keyframe clear returned success but some frames remain.");
            return any;
        }

        private static bool TrySetValueAt(object anim, int frame, double value)
        {
            var values = GetPropObj(anim, "Values");
            if (values is IList list && list.Count > 0)
            {
                var frames = KeyframeMutationVerification.ReadFrames(anim);
                int index;
                if (frames.Count + 1 == list.Count)
                {
                    int match = frames.FindIndex(f => f == frame);
                    index = frame == 0 && (frames.Count == 0 || frames[0] != 0)
                        ? 0 : match >= 0 ? match + 1 : -1;
                }
                else
                    index = frames.FindIndex(f => f == frame);
                if (index < 0 || index >= list.Count) return false;
                var entry = list[index];
                if (entry != null && KeyframeValueMutation.TrySet(entry, value))
                    return true;
            }
            foreach (var name in new[] { "DefaultValue", "Value" })
            {
                var p = anim.GetType().GetProperty(name);
                if (p?.CanWrite == true && frame == 0)
                {
                    p.SetValue(anim, Convert.ChangeType(value, p.PropertyType, CultureInfo.InvariantCulture));
                    return true;
                }
            }
            return false;
        }

        private static bool TryInvokeNamed(object animation, object target, IEnumerable<string> names, params object[] args)
        {
            var frames = KeyframeMutationVerification.ReadFrames(animation);
            var values = KeyframeMutationVerification.ReadValues(animation);
            bool readDefault = frames.Count == 0 && values.Count == 0;
            var defaultValue = readDefault ? KeyframeMutationVerification.ReadDefaultValue(animation) : null;
            return KeyframeMethodInvoker.TryInvokeNamed(target, names, () =>
            {
                if (KeyframeMutationVerification.HasObservableChange(
                        frames, values, KeyframeMutationVerification.ReadFrames(animation),
                        KeyframeMutationVerification.ReadValues(animation)) ||
                    (readDefault && (!defaultValue.HasValue ||
                        defaultValue != KeyframeMutationVerification.ReadDefaultValue(animation))))
                    throw new InvalidOperationException("A failed native keyframe call left the animation changed or unverified.");
            }, args);
        }
    }
}
