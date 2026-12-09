"""Opt-in YMM4 4.56.x keyframe end-to-end smoke test for Issue #140.

Run only on a disposable copy of a project with a test image item.
The script inserts, re-edits, and then removes *new* keyframes; it does not save the project.
It deliberately refuses to overwrite existing keyframes at the test frame.
"""
from __future__ import annotations

import argparse
from functools import partial
from dataclasses import dataclass
import math
import ntpath
import posixpath
import re
import sys
from urllib.parse import quote

import httpx

from jobs import is_absolute_media_path
from scene_media import is_known_item_type
from ymm4_connection import connection_settings


MAX_FRAME = 2_147_483_647


@dataclass(frozen=True)
class ImageProbeState:
    at: int
    revision: str | None
    timeline_id: str | None
    start: int
    length: int
    layer: int | None
    source_path: str | None


def image_source_identity(path: object) -> str | None:
    if (not isinstance(path, str) or path != path.strip() or len(path) > 32767 or
            any(0xD800 <= ord(char) <= 0xDFFF for char in path) or
            not is_absolute_media_path(path)):
        return None
    if ntpath.splitdrive(path)[0]:
        return ntpath.normcase(ntpath.normpath(path))
    return posixpath.normpath(path)


class ProbeError(RuntimeError):
    def __init__(self, message: str, code: str | None = None):
        super().__init__(message)
        self.code = code


def api(client: httpx.Client, base: str, headers: dict[str, str],
        method: str, path: str, payload: dict | None = None) -> dict:
    try:
        response = client.request(method, base + path, headers=headers, json=payload)
        response.raise_for_status()
        result = response.json()
    except (httpx.HTTPError, ValueError) as exc:
        raise ProbeError(f"{method} {path}: HTTP/JSON failure: {exc}") from exc
    if not isinstance(result, dict) or result.get("success") is not True:
        code = result.get("error_code") if isinstance(result, dict) else "INVALID_RESPONSE"
        rejected = (isinstance(result, dict) and result.get("success") is False and
                    result.get("outcome_unknown", False) is False)
        raise ProbeError(f"{method} {path}: plugin rejected request ({code})",
                         code if rejected and isinstance(code, str) else None)
    if ("error" in result or "error_code" in result or
            result.get("outcome_unknown", False) is not False):
        raise ProbeError(f"{method} {path}: contradictory response")
    return result


def _read_item_keyframes(client: httpx.Client, base: str, headers: dict[str, str],
                         item_id: str, query: str, expected_timeline_id: str | None) -> dict:
    path = f"/items/keyframes?item_id={quote(item_id, safe='')}&{query}"
    result = api(client, base, headers, "GET", path)
    if result.get("item_id") != item_id:
        raise ProbeError("Keyframe readback did not identify the requested item")
    if (result.get("timeline_id") != expected_timeline_id
            or ("timeline_id" in result and not valid_timeline_id(result["timeline_id"]))):
        raise ProbeError("Keyframe readback timeline did not match the item inventory")
    return result


def valid_keyframe_rows(frames: object, *, item_start_frame: int | None = None) -> bool:
    if not isinstance(frames, list):
        return False
    seen = set()
    for frame in frames:
        if not isinstance(frame, dict):
            return False
        at = frame.get("at")
        if type(at) is not int or not 0 <= at <= MAX_FRAME or at in seen or "value" not in frame:
            return False
        value = frame["value"]
        # An animation can share a frame without owning a value at that frame.
        # A reported value must be a finite number, including in untouched animations.
        if value is not None and (type(value) not in (int, float)
                                  or not -sys.float_info.max <= value <= sys.float_info.max):
            return False
        if "absolute_frame" in frame:
            absolute = frame["absolute_frame"]
            if type(absolute) is not int or not at <= absolute <= MAX_FRAME:
                return False
            if item_start_frame is not None and absolute != item_start_frame + at:
                return False
        seen.add(at)
    return True


def keyframes(client: httpx.Client, base: str, headers: dict[str, str],
              item_id: str, prop: str, *, item_start_frame: int,
              expected_timeline_id: str | None) -> tuple[list[dict], str]:
    result = _read_item_keyframes(client, base, headers, item_id, f"prop={quote(prop, safe='')}",
                                  expected_timeline_id)
    animations = result.get("animations")
    if not isinstance(animations, list):
        raise ProbeError(f"{prop}: malformed animation response")
    matches = [a for a in animations
               if isinstance(a, dict) and a.get("prop") == prop]
    if len(matches) != 1:
        raise ProbeError(f"{prop}: Animation or keyframes unavailable")
    frames = matches[0].get("keyframes")
    if not valid_keyframe_rows(frames, item_start_frame=item_start_frame):
        raise ProbeError(f"{prop}: malformed keyframe readback")
    revision = result.get("revision")
    if not isinstance(revision, str) or not revision:
        raise ProbeError(f"{prop}: revision unavailable; refusing unsafe edit")
    return frames, revision


def has_frame(frames: list[dict], at: int) -> bool:
    return any(frame["at"] == at for frame in frames)


def snapshot_all_animations(client: httpx.Client, base: str,
                            headers: dict[str, str], item_id: str, *,
                            item_start_frame: int,
                            expected_timeline_id: str | None,
                            require_timeline_guard: bool = False) -> tuple[dict[str, list[dict]], str]:
    """Snapshot every animation, not only Zoom/X, before any write.

    YMM4 may share one KeyFrames collection across multiple properties.
    Removing a test key can alter unrelated animations; a successful cleanup
    must restore the complete observable item state.
    """
    result = _read_item_keyframes(client, base, headers, item_id, "strict_inventory=1", expected_timeline_id)
    if require_timeline_guard and result.get("supports_expected_timeline_id") is not True:
        raise ProbeError("Probe requires host support for timeline-bound keyframe writes")
    if result.get("inventory_complete") is not True:
        raise ProbeError("Incomplete animation inventory; refusing edit")
    animations = result.get("animations")
    if not isinstance(animations, list) or not animations:
        raise ProbeError("Cannot snapshot all item animations; refusing edit")
    snapshot: dict[str, list[dict]] = {}
    for animation in animations:
        if not isinstance(animation, dict):
            raise ProbeError("Malformed animation inventory; refusing edit")
        prop, frames = animation.get("prop"), animation.get("keyframes")
        if (not isinstance(prop, str) or not prop or prop in snapshot
                or not valid_keyframe_rows(frames, item_start_frame=item_start_frame)):
            raise ProbeError("Malformed animation inventory; refusing edit")
        snapshot[prop] = frames
    revision = result.get("revision")
    if not isinstance(revision, str) or not revision:
        raise ProbeError("Animation inventory revision unavailable; refusing edit")
    return snapshot, revision


def valid_timeline_id(value: object) -> bool:
    return isinstance(value, str) and re.fullmatch(r"timeline:[0-9a-f]{32}", value) is not None


def validate_test_item(client: httpx.Client, base: str,
                       headers: dict[str, str], item_id: str, at: int | None,
                       *, require_persistent: bool = False) -> ImageProbeState:
    """Resolve the test frame and image identity from one inventory."""
    try:
        response = client.get(base + "/items", headers=headers)
        response.raise_for_status()
        payload = response.json()
    except (httpx.HTTPError, ValueError) as exc:
        raise ProbeError(f"Cannot inspect target timeline item: {exc}") from exc
    if (not isinstance(payload, dict) or payload.get("success", True) is not True
            or "error" in payload or "error_code" in payload
            or payload.get("outcome_unknown", False) is not False
            or not isinstance(payload.get("items"), list)):
        raise ProbeError("Malformed timeline item inventory; refusing edit")
    items = payload["items"]
    count = payload.get("count", len(items))
    if type(count) is not int or count != len(items):
        raise ProbeError("Malformed timeline item inventory; reported count does not match")
    if any(not isinstance(item, dict) for item in items):
        raise ProbeError("Malformed timeline item inventory; refusing edit")
    matches = [item for item in items if item.get("item_id") == item_id]
    if len(matches) != 1:
        raise ProbeError("Target item must exist exactly once; refusing edit")
    item = matches[0]
    if require_persistent and item.get("identity_persistent") is not True:
        raise ProbeError("Test item must have a unique persistent ID across project reloads")
    if not is_known_item_type(item.get("type"), ("imageitem",)):
        raise ProbeError("Target item is not an image; refusing edit")
    length = item.get("length")
    if type(length) is not int or not 1 <= length <= MAX_FRAME:
        raise ProbeError(f"Frame {at} is outside the target item length; refusing edit")
    start = item.get("frame")
    if type(start) is not int or not 0 <= start <= MAX_FRAME:
        raise ProbeError("Target image start frame is unavailable; refusing edit")
    frame = length - 1 if at is None else at
    if type(frame) is not int or not 0 < frame < length or frame > MAX_FRAME - start:
        raise ProbeError(f"Frame {frame} is outside the target item length; refusing edit")
    revision = item.get("revision")
    timeline_id = payload.get("timeline_id")
    if "timeline_id" in payload and not valid_timeline_id(timeline_id):
        raise ProbeError("Live timeline identity is unavailable")
    layer = item.get("layer")
    if layer is not None and (type(layer) is not int or not 0 <= layer <= MAX_FRAME):
        raise ProbeError("Target image layer is invalid")
    source = item.get("source_path")
    source_path = image_source_identity(source)
    if source is not None and source_path is None:
        raise ProbeError("Target image source path is invalid")
    return ImageProbeState(frame, revision if isinstance(revision, str) else None,
                           timeline_id, start, length, layer, source_path)



def _unacknowledged_insert_is_isolated(current: dict[str, list[dict]],
                                       baseline: dict[str, list[dict]],
                                       prop: str, at: int, value: float) -> bool:
    """Only clean up a failed/unknown POST when its exact effect is identifiable.

    A timeout or plugin error may have raced with another editor. Without an
    acknowledged revision, deleting a frame merely because it exists could
    delete that editor's work. Shared-frame changes are also ambiguous here.
    """
    if current.keys() != baseline.keys() or prop not in current:
        return False
    if any(current[name] != original for name, original in baseline.items()
           if name != prop):
        return False
    added = [entry for entry in current[prop] if entry["at"] == at]
    if len(added) != 1:
        return False
    observed = added[0].get("value")
    return (type(observed) in (int, float) and math.isfinite(observed)
            and math.isclose(observed, value, rel_tol=1e-5, abs_tol=1e-5)
            and [entry for entry in current[prop] if entry["at"] != at]
            == baseline[prop])


def _original_keys_unchanged(current: dict[str, list[dict]],
                             baseline: dict[str, list[dict]], prop: str, at: int) -> bool:
    # Adding a shared frame can expose a placeholder in another animation.
    # Its explicit null is safe, but a real value could be lost on removal.
    return current.keys() == baseline.keys() and all(
        [frame for frame in current[name]
         if frame["at"] != at or (name != prop and frame["value"] is not None)]
        == original for name, original in baseline.items()
    )


def run_probe(client: httpx.Client, base: str, headers: dict[str, str],
              item_id: str, at: int | None, values: dict[str, float]) -> None:
    last_frame = at is None
    initial = validate_test_item(client, base, headers, item_id, at)
    at, item_revision, timeline_id, item_start = initial.at, initial.revision, initial.timeline_id, initial.start
    if timeline_id is None:
        raise ProbeError("Probe requires a live timeline identity; refusing edit")
    read_frames = partial(keyframes, client, base, headers, item_id,
                          item_start_frame=item_start, expected_timeline_id=timeline_id)
    read_inventory = partial(snapshot_all_animations, client, base, headers, item_id,
                             item_start_frame=item_start, expected_timeline_id=timeline_id)

    def verify_active_item(prop: str, expected_revision: str) -> None:
        current = validate_test_item(
            client, base, headers, item_id, None if last_frame else at)
        if current.timeline_id != timeline_id:
            raise ProbeError(f"{prop}: live timeline changed or became unavailable")
        if current.start != item_start:
            raise ProbeError(f"{prop}: item start frame changed; refusing edit")
        if current.length != initial.length or current.at != at or current.revision != expected_revision:
            raise ProbeError(f"{prop}: item length or revision changed; refusing edit")
        if current.layer != initial.layer or current.source_path != initial.source_path:
            raise ProbeError(f"{prop}: image layer or source changed; refusing edit")

    def mutate(prop: str, revision: str, action: str, **parameters: float) -> dict:
        operation = {"item_id": item_id, "prop": prop, "action": action, "at": at}
        receipt = api(client, base, headers, "POST", "/items/keyframe",
                      {**operation, "expected_revision": revision,
                       "expected_timeline_id": timeline_id, **parameters})
        if type(receipt.get("at")) is not int or any(
                receipt.get(field) != expected for field, expected in operation.items()):
            raise ProbeError(f"{prop}: {action} receipt did not identify the requested operation",
                             "KEYFRAME_RECEIPT_MISMATCH")
        return receipt

    # Capture every property before writing: YMM4 may share one KeyFrames
    # collection among Zoom, X and other animation properties.
    baseline, baseline_revision = read_inventory(require_timeline_guard=True)
    if item_revision != baseline_revision:
        raise ProbeError("Item length could not be verified against the animation revision; refusing edit")
    for prop, frames in baseline.items():
        if has_frame(frames, at):
            raise ProbeError(f"{prop}: frame {at} already exists; refusing overwrite")
    for prop in values:
        if prop not in baseline:
            raise ProbeError(f"{prop}: Animation or keyframes unavailable")
        frames, revision = read_frames(prop)
        if revision != baseline_revision:
            raise ProbeError(f"{prop}: item changed during preflight; refusing edit")
        if frames != baseline[prop]:
            raise ProbeError(f"{prop}: inconsistent preflight readback; refusing edit")

    # KeyFrames can be shared by all animations on a YMM4 timeline item.
    # Test one property at a time: remove Zoom's frame before inserting X's,
    # otherwise the first edit can create a shared frame for the second.
    for prop, value in values.items():
        touched = False
        cleanup_revision: str | None = None
        observed_probe_frames: list[dict] | None = None
        failure: Exception | None = None
        cleanup_error: Exception | None = None
        try:
            # Check the complete inventory again before EACH write. A prior
            # probe/cleanup or another editor may have changed an unrelated
            # animation since the initial preflight. A matching Zoom/X list
            # alone is not sufficient evidence that the item is unchanged.
            current, current_revision = read_inventory()
            if current != baseline:
                raise ProbeError(f"{prop}: animation inventory changed; refusing edit")
            frames, revision = read_frames(prop)
            if revision != current_revision or frames != current[prop]:
                raise ProbeError(f"{prop}: item changed before write; refusing edit")
            verify_active_item(prop, revision)
            # Record BEFORE the POST: a failed request might have mutated YMM4.
            touched = True
            result = mutate(prop, revision, "set", value=value)
            # Prefer the revision returned by the mutation itself: another
            # caller may edit the item before the next readback.
            returned_revision = result.get("revision")
            # A successful HTTP response without the mutation's revision is
            # not evidence that the frame still belongs to this probe. Another
            # editor could update the item before our next GET; adopting that
            # newer readback revision would authorize deleting their changes.
            # Fail closed and use only the isolated-insert cleanup path below.
            if not isinstance(returned_revision, str) or not returned_revision:
                raise ProbeError(
                    f"{prop}: mutation succeeded without revision; "
                    "refusing unverified success")
            cleanup_revision = returned_revision
            frames, readback_revision = read_frames(prop)
            if cleanup_revision is not None and readback_revision != cleanup_revision:
                raise ProbeError(f"{prop}: item changed after write; refusing cleanup")
            cleanup_revision = readback_revision
            observed_probe_frames = frames
            matches = [f for f in frames if f["at"] == at]
            if len(matches) != 1:
                raise ProbeError(f"{prop}: inserted frame not uniquely visible")
            actual = matches[0].get("value")
            if (isinstance(actual, bool) or not isinstance(actual, (int, float))
                    or not math.isfinite(actual)
                    or not math.isclose(actual, value, rel_tol=1e-5, abs_tol=1e-5)):
                raise ProbeError(f"{prop}: wrong value after insertion: {actual!r}")
            # Exercise the second half of #140: editing an EXISTING keyframe.
            # Use a distinct, finite value without changing the frame. This
            # checks that the host replaces rather than appends a duplicate.
            reedit_value = value * 0.9 if abs(value) >= 1.0 else value + 0.5
            current, inventory_revision = read_inventory()
            if inventory_revision != cleanup_revision or current.get(prop) != frames:
                raise ProbeError(f"{prop}: item changed before re-edit")
            if not _original_keys_unchanged(current, baseline, prop, at):
                raise ProbeError(f"{prop}: original keyframes or unrelated animation changed; refusing re-edit")
            print(f"PASS {prop}: inserted frame={at} value={actual}")
            verify_active_item(prop, cleanup_revision)
            reedit = mutate(prop, cleanup_revision, "set", value=reedit_value)
            new_revision = reedit.get("revision")
            if not isinstance(new_revision, str) or not new_revision:
                # Keep the last acknowledged revision. If the host actually
                # mutated, the cleanup guard below will refuse a stale write.
                raise ProbeError(f"{prop}: re-edit succeeded without revision")
            cleanup_revision = new_revision
            observed_probe_frames = None
            frames, readback_revision = read_frames(prop)
            if readback_revision != cleanup_revision:
                raise ProbeError(f"{prop}: item changed after re-edit; refusing cleanup")
            observed_probe_frames = frames
            matches = [f for f in frames if f["at"] == at]
            if len(matches) != 1:
                raise ProbeError(f"{prop}: re-edit created a missing or duplicate frame")
            actual = matches[0].get("value")
            if (type(actual) not in (int, float) or not math.isfinite(actual)
                    or not math.isclose(actual, reedit_value,
                                        rel_tol=1e-5, abs_tol=1e-5)):
                raise ProbeError(f"{prop}: wrong value after re-edit: {actual!r}")
            print(f"PASS {prop}: re-edited frame={at} value={actual}")
        except Exception as exc:
            failure = exc
            # A confirmed rejection only applies to the most recent request.
            # A rejected re-edit can still leave the original probe key behind.
            if isinstance(exc, ProbeError):
                if exc.code == "KEYFRAME_RECEIPT_MISMATCH":
                    # A conflicting acknowledgement cannot authorize another write.
                    cleanup_error = exc
                elif exc.code in {"REVISION_CONFLICT", "KEYFRAME_TIMELINE_CHANGED"}:
                    if cleanup_revision is None:
                        touched = False
                    else:
                        cleanup_error = ProbeError(
                            f"{exc.code}: an earlier probe keyframe may remain; refusing cleanup")
        finally:
            if touched and cleanup_error is None:
                try:
                    frames, revision = read_frames(prop)
                    if has_frame(frames, at):
                        if cleanup_revision is not None and revision != cleanup_revision:
                            raise ProbeError(
                                f"{prop}: item changed after readback; refusing cleanup")
                        if observed_probe_frames is not None and frames != observed_probe_frames:
                            raise ProbeError(f"{prop}: keyframes changed before cleanup")
                        current, inventory_revision = read_inventory()
                        if inventory_revision != revision or current.get(prop) != frames:
                            raise ProbeError(f"{prop}: item changed after readback; refusing cleanup")
                        if cleanup_revision is None:
                            # The POST failed or its response was lost. A new
                            # frame might belong to another editor, not us.
                            if not _unacknowledged_insert_is_isolated(current, baseline, prop, at, value):
                                raise ProbeError(
                                    f"{prop}: unacknowledged edit is ambiguous; "
                                    "refusing destructive cleanup")
                        elif not _original_keys_unchanged(current, baseline, prop, at):
                            raise ProbeError(
                                f"{prop}: original keyframes or unrelated animation changed; refusing cleanup")
                        verify_active_item(prop, revision)
                        removed = mutate(prop, cleanup_revision or revision, "remove")
                        revision = removed.get("revision")
                        if not isinstance(revision, str) or not revision:
                            raise ProbeError(f"{prop}: removal response is missing its revision")
                    # Removing a shared frame may silently alter unrelated
                    # Animation values or pre-existing frames. Verify the
                    # entire inventory, including added/removed properties.
                    restored, restored_revision = read_inventory()
                    if restored_revision != revision:
                        raise ProbeError(f"{prop}: revision changed before cleanup readback")
                    verify_active_item(prop, restored_revision)
                    if restored != baseline:
                        changed = sorted(set(restored) ^ set(baseline))
                        changed += sorted(name for name in restored.keys() & baseline.keys()
                                          if restored[name] != baseline[name])
                        raise ProbeError(
                            f"{', '.join(changed)}: original keyframes changed after "
                            f"{prop} cleanup; restore the test project from backup")
                    print(f"PASS {prop}: all original item animations restored")
                except Exception as exc:
                    cleanup_error = exc
        if cleanup_error is not None:
            raise ProbeError(f"CLEANUP FAILED: {prop}: {cleanup_error}; "
                             "restore your disposable project from backup") from failure
        if failure is not None:
            raise ProbeError(str(failure)) from failure


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--item-id", required=True, help="ID of an image in a disposable project")
    frames = parser.add_mutually_exclusive_group(required=True)
    frames.add_argument("--at", type=int, help="unused relative frame, > 0 and < item length")
    frames.add_argument("--last-frame", action="store_true", help="use the target image's current length minus one")
    parser.add_argument("--zoom", type=float, required=True, help="safe test Zoom value for this YMM4 build")
    parser.add_argument("--x", type=float, required=True, help="safe test X position for this YMM4 build")
    parser.add_argument("--confirm-test-project", action="store_true",
                        help="I have backed up and opened a disposable test project")
    args = parser.parse_args(argv)
    if (not args.confirm_test_project or not args.item_id.strip()
            or (not args.last_frame and not 0 < args.at <= 2_147_483_647)
            or not math.isfinite(args.zoom) or not math.isfinite(args.x)):
        parser.error("requires --confirm-test-project, a valid item ID, a positive frame, and finite values")
    try:
        base, headers = connection_settings()
        # Never send the local auth token to an HTTP(S) proxy.
        with httpx.Client(timeout=10.0, trust_env=False) as client:
            run_probe(client, base, headers, args.item_id, args.at,
                      {"Zoom": args.zoom, "X": args.x})
    except (ProbeError, ValueError) as exc:
        print(f"FAIL: {exc}", file=sys.stderr)
        return 1
    print("PASS: Zoom/X insertion, re-edit, readback and removal; save/reopen still needs manual verification")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
