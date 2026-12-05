"""Plan bounded Volume keyframes around the current voice spans."""

import math
import struct
import unicodedata

from editing import finite_number, integer


def valid_identifier(value, *, max_length=1024):
    """Reject ambiguous, unbounded, or unsafe host item IDs/revisions."""
    return (isinstance(value, str) and 1 <= len(value) <= max_length and
            value == value.strip() and
            not any(ord(ch) < 32 or 127 <= ord(ch) <= 159 or
                    0xD800 <= ord(ch) <= 0xDFFF or
                    unicodedata.category(ch) in ('Cf', 'Zl', 'Zp') or ord(ch) == 0x034F for ch in value))


def _finite_input(value, name):
    """Normalize very large Python integers to the same input error as NaN/inf."""
    try:
        return finite_number(value, name)
    except OverflowError as exc:
        raise ValueError(f"{name} must be a finite number") from exc


def item_span(item, label):
    """Read the half-open span and validate any host-reported end frame."""
    start = integer(item.get("frame"), f"{label}.frame")
    length = integer(item.get("length"), f"{label}.length", 1)
    end = integer(start + length, f"{label}.end")
    for field in ("endFrame", "end_frame"):
        if field in item and integer(item[field], f"{label}.{field}") != end:
            raise ValueError(f"{label}.{field} must equal frame + length")
    return start, end


def plan(bgm: dict, voices: list[dict], base_volume: float, *, ratio: float = .3,
         attack_frames: int = 5, release_frames: int = 10) -> list[dict]:
    if not isinstance(bgm, dict):
        raise ValueError("bgm must be an object")
    ratio = _finite_input(ratio, "duck_ratio")
    if not 0 < ratio < 1:
        raise ValueError("duck_ratio must be in (0, 1)")
    attack_frames = integer(attack_frames, "attack_frames", 1, 300)
    release_frames = integer(release_frames, "release_frames", 1, 300)
    base_volume = _finite_input(base_volume, "base_volume")
    if base_volume <= 0:
        raise ValueError("base_volume must be positive")
    start, end = item_span(bgm, "bgm")
    length = end - start
    if not isinstance(voices, list) or len(voices) > 500:
        raise ValueError("at most 500 voice items are supported")
    spans = []
    for index, voice in enumerate(voices):
        if not isinstance(voice, dict):
            raise ValueError(f"voices[{index}] must be an object")
        frame, tail = item_span(voice, "voice")
        if frame < end and tail > start:
            spans.append((max(frame, start), min(tail, end)))
    merged = []
    for left, right in sorted(spans):
        if merged and left - merged[-1][1] <= attack_frames + release_frames:
            merged[-1] = (merged[-1][0], max(right, merged[-1][1]))
        else:
            merged.append((left, right))
    # No overlapping voice means no attenuation is needed. In particular,
    # subnormal volumes must not fail precision checks for a no-op plan.
    if not merged:
        return []
    points = {}
    low = base_volume * ratio
    if not math.isfinite(low):
        raise ValueError("ducked volume must be finite")
    if low == 0:
        raise ValueError("duck_ratio underflows to zero volume")
    if low >= base_volume:
        raise ValueError("duck_ratio does not reduce volume at this precision")
    for left, right in merged:
        attack = max(start, left - attack_frames)
        if attack < left:
            points[attack - start] = base_volume
        points[left - start] = low
        if right < end:
            points[right - start] = low
            # Do not jump back to full volume at the final audible frame when
            # there is not enough room for the requested release transition.
            if right + release_frames < end:
                points[right + release_frames - start] = base_volume
    if len(points) > 2000:
        raise ValueError("ducking plan exceeds 2000 keyframes")
    return [{"at": at, "value": value} for at, value in sorted(points.items())]


def _volume_matches(observed: float, requested: float) -> bool:
    if math.isclose(observed, requested, rel_tol=1e-9, abs_tol=0.0):
        return True
    # A YMM4 animation may store System.Single, which the plugin reads as a
    # round-trippable decimal. Accept the same Single value without widening
    # the tolerance enough to accept a neighboring Single value.
    try:
        encoded = struct.pack("!f", requested)
        return encoded != b"\x00\x00\x00\x00" and struct.pack("!f", observed) == encoded
    except OverflowError:
        return False


def verify_keyframes(report: dict, revision: str, points: list[dict], base_volume: float,
                     *, expected_item_id: str | None = None,
                     expected_start_frame: int | None = None,
                     expected_timeline_id: str | None = None) -> bool:
    """Verify the complete curve and any supplied item and timeline identities."""
    if (expected_item_id is not None and
            (not valid_identifier(expected_item_id) or
             not isinstance(report, dict) or report.get("item_id") != expected_item_id)):
        return False
    if (expected_start_frame is not None and
            (type(expected_start_frame) is not int or not 0 <= expected_start_frame <= 2_147_483_647)):
        return False
    if (not valid_identifier(revision, max_length=256) or
            not isinstance(report, dict) or report.get("success") is not True or
            "error" in report or "error_code" in report or
            report.get("outcome_unknown", False) is not False or
            (expected_timeline_id is not None and report.get("timeline_id") != expected_timeline_id) or
            report.get("revision") != revision or not isinstance(report.get("animations"), list) or
            len(report["animations"]) > 256):
        return False
    # An unrelated malformed animation means the host snapshot is incomplete.
    # Do not accept a matching Volume curve from an untrustworthy response.
    if any(not isinstance(a, dict) or not isinstance(a.get("prop"), str) or
           not a["prop"] or not isinstance(a.get("keyframes"), list)
           for a in report["animations"]):
        return False
    # Duplicate property entries make the host snapshot ambiguous, even when
    # the Volume entry itself appears valid.
    props = [a["prop"] for a in report["animations"]]
    if len(set(props)) != len(props):
        return False
    # Every animation must have a well-formed curve. A corrupt unrelated
    # curve means the host read-back is not a trustworthy complete snapshot.
    # All animations belong to the same timeline item. A consistent origin
    # within each curve is insufficient if different properties disagree.
    item_start = None
    for animation in report["animations"]:
        keys = animation["keyframes"]
        if len(keys) > 2001:
            return False
        seen_offsets = set()
        observed_start = None
        absolute_count = 0
        for key in keys:
            if not isinstance(key, dict) or type(key.get("at")) is not int:
                return False
            at = key["at"]
            if not 0 <= at <= 2_147_483_647 or at in seen_offsets:
                return False
            seen_offsets.add(at)
            value = key.get("value")
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                return False
            try:
                if not math.isfinite(value):
                    return False
            except OverflowError:
                return False
            if "absolute_frame" in key:
                absolute_count += 1
                absolute = key["absolute_frame"]
                if type(absolute) is not int or not at <= absolute <= 2_147_483_647:
                    return False
                start = absolute - at
                if observed_start is not None and observed_start != start:
                    return False
                observed_start = start
        if 0 < absolute_count < len(keys):
            return False
        # When the caller requires a verified timeline origin, every populated
        # animation must carry absolute-frame evidence, not just Volume.
        if expected_start_frame is not None and keys and absolute_count != len(keys):
            return False
        if observed_start is not None:
            if item_start is not None and observed_start != item_start:
                return False
            item_start = observed_start
            if expected_start_frame is not None and observed_start != expected_start_frame:
                return False
    volume = [a for a in report["animations"] if a["prop"] == "Volume"]
    found = volume[0].get("keyframes") if len(volume) == 1 else None
    # A non-finite expected value (especially NaN) must never verify as equal:
    # abs(actual - NaN) >= tolerance is False for *every* actual value.
    if (not isinstance(points, list) or len(points) > 2000 or
            isinstance(base_volume, bool) or not isinstance(base_volume, (int, float))):
        return False
    try:
        base_volume = finite_number(base_volume, "base_volume")
        if base_volume <= 0:
            return False
        expected = {}
        for point in points:
            if not isinstance(point, dict):
                return False
            at = integer(point.get("at"), "keyframe.at")
            raw_value = point.get("value")
            if at in expected or isinstance(raw_value, bool) or not isinstance(raw_value, (int, float)):
                return False
            expected[at] = finite_number(raw_value, "keyframe.value")
            if expected[at] <= 0:
                return False
        expected.setdefault(0, base_volume)
        if (expected_start_frame is not None and
                any(expected_start_frame + at > 2_147_483_647 for at in expected)):
            return False
    except (ValueError, OverflowError):
        return False
    if not isinstance(found, list) or len(found) > 2001 or len(found) != len(expected):
        return False
    seen = set()
    # All absolute positions in a host snapshot must describe the same item
    # start, even when the caller did not supply an expected start frame.
    observed_start = None
    absolute_frame_count = 0
    for key in found:
        if (not isinstance(key, dict) or isinstance(key.get("value"), bool) or
                not isinstance(key.get("value"), (int, float))):
            return False
        try:
            at = integer(key.get("at"), "keyframe.at")
            value = finite_number(key["value"], "keyframe.value")
        except (ValueError, OverflowError):
            return False
        if at in seen or at not in expected or value <= 0:
            return False
        requested = expected[at]
        if (requested < base_volume <= value or not _volume_matches(value, requested)):
            return False
        if "absolute_frame" in key:
            absolute_frame_count += 1
            absolute = key["absolute_frame"]
            if (type(absolute) is not int or not at <= absolute <= 2_147_483_647 or
                    (expected_start_frame is not None and
                     absolute != expected_start_frame + at)):
                return False
            start = absolute - at
            if observed_start is not None and start != observed_start:
                return False
            observed_start = start
        seen.add(at)
    # Mixed absolute/relative-only snapshots cannot establish a coherent
    # timeline origin for the entire returned curve.
    if 0 < absolute_frame_count < len(found):
        return False
    # A caller-supplied start frame must be corroborated by the host echo.
    # Relative-only keyframes cannot establish the item timeline origin.
    if expected_start_frame is not None and found and absolute_frame_count != len(found):
        return False
    return True
