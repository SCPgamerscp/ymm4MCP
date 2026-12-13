"""Declarative EditPlan: validate, hash, and diff against a timeline snapshot."""
from __future__ import annotations

import hashlib
import json
import math
import ntpath
import re
from pathlib import Path

from editing import integer, validate_timeline
from jobs import MAX_IDEMPOTENCY, is_absolute_media_path
from scene_media import is_known_item_type

MAX_SCENES = 200
MAX_ITEMS = 1000
MAX_ID_LEN = 64
MAX_TEXT = 10000
MAX_REASON = 200
_CHECKPOINT_ID = re.compile(r"^cp_[A-Za-z0-9]{8,64}$")
KIND = {
    "video": "video", "audio": "audio", "bgm": "audio", "se": "audio",
    "image": "image", "text": "text", "subtitle": "text",
    "dialogue": "voice", "voice": "voice", "tachie": "tachie", "face": "face",
}
ITEM_FIELDS = {
    "video": {"id", "type", "layer", "frame", "length", "source"},
    "audio": {"id", "type", "layer", "frame", "length", "source"},
    "image": {"id", "type", "layer", "frame", "length", "source"},
    "text": {"id", "type", "layer", "frame", "length", "text"},
    "voice": {"id", "type", "layer", "frame", "length", "text", "character"},
    "tachie": {"id", "type", "layer", "frame", "length", "character"},
    "face": {"id", "type", "layer", "frame", "length", "character"},
}


def checkpoint_id_ok(value):
    return isinstance(value, str) and _CHECKPOINT_ID.fullmatch(value) is not None


def parse_reason(args):
    if not isinstance(args, dict) or "reason" not in args:
        return None
    reason = args["reason"]
    if not isinstance(reason, str) or len(reason) > MAX_REASON:
        raise ValueError(f"reason must be a string of at most {MAX_REASON} characters")
    return reason


def _id(value, name):
    if not isinstance(value, str) or not 1 <= len(value) <= MAX_ID_LEN or not value.isascii():
        raise ValueError(f"{name} must be a 1..{MAX_ID_LEN} character ASCII id")
    if any(not ("!" <= c <= "~") or c in "/\\" for c in value):
        raise ValueError(f"{name} must contain only printable ASCII without path separators")
    return value


def _kind(type_name):
    if not isinstance(type_name, str):
        raise ValueError("type is required")
    kind = KIND.get(type_name.strip().lower())
    if kind is None:
        raise ValueError(f"unsupported item type: {type_name}")
    return kind


def host_kind(type_name):
    name = type_name.lower() if isinstance(type_name, str) else ""
    # The native face type contains "Tachie", but cannot stand in for a portrait.
    if is_known_item_type(type_name, ("face", "faceitem", "tachiefaceitem")):
        return "face"
    if is_known_item_type(type_name, ("tachie", "tachieitem")):
        return "tachie"
    for key in ("voice", "video", "audio", "image", "subtitle", "text"):
        if key in name:
            return "text" if key == "subtitle" else key
    return name or "unknown"


def parse_plan(args):
    if not isinstance(args, dict):
        raise ValueError("edit plan must be an object")
    raw = args.get("plan", args)
    if not isinstance(raw, dict):
        raise ValueError("plan must be an object")
    scenes = raw.get("scenes")
    if not isinstance(scenes, list) or not 1 <= len(scenes) <= MAX_SCENES:
        raise ValueError(f"scenes must contain 1..{MAX_SCENES} entries")
    project = raw.get("project", {})
    if not isinstance(project, dict):
        raise ValueError("project must be an object")
    extra_project = set(project) - {"fps", "width", "height"}
    if extra_project:
        raise ValueError("project contains unsupported fields")
    fps = integer(project.get("fps", args.get("fps", 30)), "fps", 1, 240)
    width = project["width"] if "width" in project else None
    height = project["height"] if "height" in project else None
    if width is not None:
        integer(width, "width", 16, 7680)
    if height is not None:
        integer(height, "height", 16, 4320)
    gap = integer(raw.get("gap", args.get("gap", 0)), "gap")
    speed = raw.get("chars_per_sec", args.get("chars_per_sec", 5))
    if isinstance(speed, bool) or not isinstance(speed, (int, float)) or not math.isfinite(speed) or not 0 < speed <= 1000:
        raise ValueError("chars_per_sec must be finite and in (0, 1000]")
    start = integer(raw.get("start_frame", args.get("start_frame", 0)), "start_frame")
    key = args.get("idempotency_key", raw.get("idempotency_key"))
    if key is not None:
        if (not isinstance(key, str) or not 1 <= len(key) <= MAX_IDEMPOTENCY
                or key.strip() != key or any(ord(c) < 32 or ord(c) == 127 for c in key)):
            raise ValueError("idempotency_key must be a 1..128 character string")
    if "dry_run" in args and not isinstance(args["dry_run"], bool):
        raise ValueError("dry_run must be boolean")
    if "atomic_scenes" in args and not isinstance(args["atomic_scenes"], bool):
        raise ValueError("atomic_scenes must be boolean")

    parsed_scenes = []
    seen_scenes = set()
    seen_items = set()
    total_items = 0
    cursor = start
    for s_index, scene in enumerate(scenes):
        if not isinstance(scene, dict):
            raise ValueError(f"scenes[{s_index}] must be an object")
        extra_scene = set(scene) - {"id", "duration_policy", "duration", "items"}
        if extra_scene:
            raise ValueError(f"scenes[{s_index}] contains unsupported fields")
        scene_id = _id(scene.get("id"), f"scenes[{s_index}].id")
        if scene_id in seen_scenes:
            raise ValueError(f"duplicate scene id: {scene_id}")
        seen_scenes.add(scene_id)
        policy = scene.get("duration_policy", "fit_content")
        if policy not in {"fit_content", "explicit"}:
            raise ValueError(f"scenes[{s_index}].duration_policy must be fit_content or explicit")
        duration = scene.get("duration")
        if policy == "explicit":
            duration = integer(duration, f"scenes[{s_index}].duration", 1)
        elif duration is not None:
            raise ValueError(f"scenes[{s_index}].duration is only valid with duration_policy=explicit")
        items = scene.get("items")
        if not isinstance(items, list) or not 1 <= len(items) <= MAX_ITEMS:
            raise ValueError(f"scenes[{s_index}].items must contain 1..{MAX_ITEMS} entries")
        total_items += len(items)
        if total_items > MAX_ITEMS:
            raise ValueError(f"plan may contain at most {MAX_ITEMS} items")
        scene_cursor = cursor
        parsed_items = []
        for i_index, item in enumerate(items):
            parsed = _parse_item(item, f"scenes[{s_index}].items[{i_index}]", fps, speed)
            if parsed["id"] in seen_items:
                raise ValueError(f"duplicate item id: {parsed['id']}")
            seen_items.add(parsed["id"])
            if parsed["frame"] is None:
                parsed["frame"] = scene_cursor
                parsed["frame_source"] = "sequential"
            else:
                parsed["frame_source"] = "explicit"
                if parsed["frame"] < cursor:
                    raise ValueError(f"scenes[{s_index}].items[{i_index}].frame precedes scene start")
            end = integer(parsed["frame"] + parsed["length"] + gap, "estimated end frame")
            if policy == "explicit" and end > cursor + duration:
                raise ValueError(f"scenes[{s_index}].items[{i_index}] exceeds explicit scene duration")
            scene_cursor = max(scene_cursor, end)
            parsed_items.append(parsed)
        scene_end = integer(cursor + duration if policy == "explicit" else scene_cursor,
                            f"scenes[{s_index}].end_frame", 1)
        if policy == "explicit" and scene_cursor - cursor > duration:
            raise ValueError(f"scenes[{s_index}] content exceeds explicit duration")
        parsed_scenes.append({
            "id": scene_id, "duration_policy": policy, "duration": duration,
            "start_frame": cursor, "end_frame": scene_end, "items": parsed_items,
        })
        cursor = scene_end
    plan = {
        "project": {k: v for k, v in {"fps": fps, "width": width, "height": height}.items() if v is not None},
        "gap": gap, "chars_per_sec": speed, "start_frame": start, "scenes": parsed_scenes,
        "total_frames": cursor, "item_count": total_items,
        "atomic_scenes": args.get("atomic_scenes", True),
    }
    if key is not None:
        plan["idempotency_key"] = key
    return plan


def _parse_item(item, prefix, fps, speed):
    if not isinstance(item, dict):
        raise ValueError(f"{prefix} must be an object")
    kind = _kind(item.get("type"))
    extra = set(item) - ITEM_FIELDS[kind]
    if extra:
        raise ValueError(f"{prefix} contains unsupported fields: {sorted(extra)}")
    parsed = {
        "id": _id(item.get("id"), f"{prefix}.id"),
        "type": item["type"].strip().lower(),
        "kind": kind,
        "layer": integer(item["layer"], f"{prefix}.layer") if "layer" in item else 0,
        "frame": integer(item["frame"], f"{prefix}.frame") if "frame" in item else None,
        "length": None,
        "length_source": "estimated",
    }
    if kind in {"video", "audio", "image"}:
        source = item.get("source")
        if not isinstance(source, str) or not source.strip():
            raise ValueError(f"{prefix}.source is required")
        source = source.strip()
        if not is_absolute_media_path(source):
            raise ValueError(f"{prefix}.source must be an absolute file path")
        parsed["source"] = source
    if kind in {"text", "voice"}:
        text = item.get("text")
        if not isinstance(text, str) or not text.strip() or len(text) > MAX_TEXT:
            raise ValueError(f"{prefix}.text is required and must be 1..{MAX_TEXT} characters")
        parsed["text"] = text
    if kind in {"voice", "tachie", "face"}:
        character = item.get("character")
        if not isinstance(character, str) or not character.strip():
            raise ValueError(f"{prefix}.character is required")
        parsed["character"] = character.strip()
    if "length" in item:
        parsed["length"] = integer(item["length"], f"{prefix}.length", 1)
        parsed["length_source"] = "explicit"
    elif kind == "image":
        raise ValueError(f"{prefix}.length is required for image items")
    elif kind == "voice":
        seconds = max(1.0, len(parsed["text"]) / speed)
        if not math.isfinite(seconds) or seconds > 2_147_483_647 / fps:
            raise ValueError(f"{prefix} estimated duration exceeds the frame range")
        parsed["length"] = max(1, math.ceil(seconds * fps))
        parsed["length_source"] = "estimated"
    else:
        parsed["length"] = 1
        parsed["length_source"] = "deferred" if kind in {"video", "audio"} else "default"
    return parsed


def plan_hash(plan, *, legacy=False):
    item_fields = ("id", "type", "kind", "layer", "frame", "length", "source", "text", "character")
    if not legacy:
        item_fields += ("frame_source", "length_source")
    payload = {
        "project": plan["project"], "gap": plan["gap"], "chars_per_sec": plan["chars_per_sec"],
        "start_frame": plan["start_frame"],
        "scenes": [
            {
                "id": scene["id"], "duration_policy": scene["duration_policy"],
                "duration": scene.get("duration"),
                "items": [
                    {field: item[field] for field in item_fields if field in item}
                    for item in scene["items"]
                ],
            }
            for scene in plan["scenes"]
        ],
    }
    if not legacy:
        payload["atomic_scenes"] = plan["atomic_scenes"]
    encoded = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def snapshot_hash(items):
    """Fingerprint the observable timeline state regardless of item ordering."""
    if not isinstance(items, list) or any(not isinstance(item, dict) for item in items):
        raise ValueError("items must be an array of objects")
    fields = ("item_id", "revision", "frame", "layer", "length",
              "type", "text", "source_path", "character")
    seen_ids = set()
    encoded_rows = []
    for item in items:
        item_id = item.get("item_id")
        if (not isinstance(item_id, str) or not item_id.strip()
                or any(ord(char) < 32 or ord(char) == 127 for char in item_id)):
            raise ValueError("snapshot item_id must be a nonempty string without control characters")
        if item_id in seen_ids:
            raise ValueError("duplicate item_id in timeline snapshot")
        seen_ids.add(item_id)
        row = {key: item[key] for key in fields if key in item}
        # Reconciliation also reads legacy path/source fields. Hash their
        # effective value so changes to those clips invalidate a review.
        source = _current_media_source(item)
        if source:
            row["source_path"] = source
        try:
            # The default JSON encoder permits NaN/Infinity, which are not
            # valid JSON values and must not become trusted snapshot hashes.
            encoded_rows.append(json.dumps(
                row, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False))
        except (TypeError, ValueError, OverflowError) as exc:
            raise ValueError("snapshot contains invalid or non-finite values") from exc
    encoded_rows.sort()
    return hashlib.sha256(json.dumps(encoded_rows, ensure_ascii=False,
                                     separators=(",", ":")).encode("utf-8")).hexdigest()


def bind_snapshot_hash(digest, timeline_id):
    """Bind a reviewed EditPlan snapshot to its live timeline when available."""
    if timeline_id is None:
        return digest
    if not isinstance(timeline_id, str) or re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None:
        raise ValueError("Invalid live timeline identity in snapshot")
    return hashlib.sha256(f"{timeline_id}:{digest}".encode("ascii")).hexdigest()


def flatten_items(plan):
    items = []
    for scene in plan["scenes"]:
        for item in scene["items"]:
            items.append({**item, "scene_id": scene["id"]})
    return items


def group_ops_by_scene(ops):
    grouped = []
    for op in ops:
        scene_id = op.get("scene_id")
        if not grouped or grouped[-1]["id"] != scene_id:
            grouped.append({"id": scene_id, "ops": [op]})
        else:
            grouped[-1]["ops"].append(op)
    return grouped


def explicit_scene_ends(plan):
    return {scene["id"]: scene["end_frame"] for scene in plan["scenes"]
            if scene["duration_policy"] == "explicit"}


def scene_duration_overrun(observed, scene_end, gap):
    if scene_end is None:
        return None
    try:
        frame = integer(observed.get("frame"), "actual frame")
        length = integer(observed.get("length"), "actual length", 1)
    except ValueError:
        # Missing timing is handled by the existing item verification path.
        return None
    actual_end = frame + length + gap
    if actual_end > scene_end:
        return {"scene_end_frame": scene_end, "actual_end_frame": actual_end}
    return None


def add_payload(item):
    payload = {"frame": item["frame"], "layer": item["layer"]}
    if item["kind"] == "voice":
        pass
    elif item.get("length") and item.get("length_source") != "deferred":
        payload["length"] = item["length"]
    if "source" in item:
        payload["path"] = item["source"]
    if "text" in item:
        payload["text"] = item["text"]
    if "character" in item:
        payload["character"] = item["character"]
    return payload


def media_path_identity(path: str) -> str:
    if ntpath.splitdrive(path)[0] and is_absolute_media_path(path):
        return ntpath.normcase(path)
    return path


def _fingerprint(kind, layer, text=None, character=None, source=None):
    if kind == "voice":
        return ("voice", layer, character, text)
    if kind in {"video", "audio", "image"}:
        path = source or text
        if isinstance(path, str):
            path = media_path_identity(path)
        return (kind, layer, path)
    if kind == "text":
        return ("text", layer, text)
    if kind in {"tachie", "face"}:
        return (kind, layer, character or text)
    return (kind, layer, text)


def _current_media_source(item):
    return item.get("source_path") or item.get("path") or item.get("source")


def _matches_media_source(current, expected_source):
    observed_source = _current_media_source(current) or current.get("text")
    return (is_absolute_media_path(observed_source)
            and media_path_identity(observed_source) == media_path_identity(expected_source))


def current_fingerprint(item):
    kind = host_kind(item.get("type"))
    return _fingerprint(kind, item.get("layer"), text=item.get("text"),
                        character=item.get("character"), source=_current_media_source(item))


def desired_fingerprint(item):
    return _fingerprint(item["kind"], item["layer"], text=item.get("text"),
                        character=item.get("character"), source=item.get("source"))


def bindings_map(bindings):
    mapped = {}
    records = bindings
    if isinstance(bindings, dict):
        records = bindings.get("items", [])
    if not isinstance(records, list):
        return mapped
    for entry in records:
        if isinstance(entry, dict) and isinstance(entry.get("id"), str) and isinstance(entry.get("item_id"), str):
            mapped[entry["id"]] = entry
    return mapped


def pick_binding(bindings, key):
    records = []
    if isinstance(bindings, dict):
        if "plan_hash" in bindings or "idempotency_key" in bindings:
            records = [bindings]
        elif isinstance(bindings.get("bindings"), list):
            records = bindings["bindings"]
    elif isinstance(bindings, list):
        records = bindings
    if not key:
        return None
    matching = [record for record in records if isinstance(record, dict) and record.get("idempotency_key") == key]
    if not matching:
        return None
    if len(matching) != 1:
        raise ValueError("EditPlan bindings contain duplicate idempotency keys")
    record = matching[0]
    items = record.get("items")
    if not isinstance(items, list):
        raise ValueError("EditPlan binding item list is unavailable")
    logical_ids, native_ids = set(), set()
    for item in items:
        if not isinstance(item, dict):
            raise ValueError("EditPlan binding item is invalid")
        logical_id, native_id = item.get("id"), item.get("item_id")
        if not isinstance(logical_id, str) or not logical_id.strip() or \
                not isinstance(native_id, str) or not native_id.strip():
            raise ValueError("EditPlan binding item identifiers are unavailable")
        if logical_id in logical_ids or native_id in native_ids:
            raise ValueError("EditPlan binding item identifiers are ambiguous")
        logical_ids.add(logical_id)
        native_ids.add(native_id)
    return record


def item_content_mismatches(kind, expected_text, observed, *, expected_character=None):
    """Check portrait and face types, and verify text and available dialogue speakers."""
    if kind in ("face", "tachie"):
        return [] if host_kind(observed.get("type")) == kind else ["type"]
    if expected_text is None:
        return []
    fields = []
    if kind not in ("text", "voice") or not is_known_item_type(observed.get("type"), (kind + "item",)):
        fields.append("type")
    actual = observed.get("text")
    if not isinstance(actual, str) or actual.replace("\r\n", "\n") != expected_text.replace("\r\n", "\n"):
        fields.append("text")
    # Older hosts omit character; an explicit unknown or different value cannot verify a speaker.
    if expected_character is not None and "character" in observed and observed["character"] != expected_character:
        fields.append("character")
    return fields


def binding_conflict(plan, current_items, record):
    """Reject key reuse, unrelated bindings, or edits to items claimed by this plan."""
    if not isinstance(record, dict):
        return None
    expected_hash = plan_hash(plan)
    scene_ends = explicit_scene_ends(plan)
    if record.get("plan_hash") != expected_hash:
        if record.get("plan_hash") != plan_hash(plan, legacy=True):
            return {
                "success": False, "error_code": "IDEMPOTENCY_KEY_CONFLICT",
                "error": "idempotency_key is already bound to a different EditPlan",
                "idempotency_key": plan.get("idempotency_key"),
                "plan_hash": expected_hash, "bound_plan_hash": record.get("plan_hash"),
                "rolled_back": False,
            }
    desired = flatten_items(plan)
    mapped = bindings_map(record)
    unexpected = sorted(mapped.keys() - {item["id"] for item in desired})
    if unexpected:
        return {
            "success": False, "error_code": "EDIT_STATE_CONFLICT",
            "error": "Saved bindings contain item identifiers outside this EditPlan",
            "idempotency_key": plan.get("idempotency_key"),
            "unexpected_binding_ids": unexpected, "rolled_back": False,
        }
    current_by_id = {item.get("item_id"): item for item in current_items
                     if isinstance(item, dict) and isinstance(item.get("item_id"), str)}
    changed = []
    for item in desired:
        bound = mapped.get(item["id"])
        if not bound:
            continue
        current = current_by_id.get(bound["item_id"])
        if current is None:  # A deleted item can be reconciled.
            continue
        overrun = scene_duration_overrun(current, scene_ends.get(item["scene_id"]), plan["gap"])
        if overrun is not None:
            changed.append({"id": item["id"], "item_id": bound["item_id"],
                            "scene_id": item["scene_id"], "reason": "SCENE_DURATION_EXCEEDED",
                            **overrun})
            continue
        expected_revision = bound.get("revision")
        actual_revision = current.get("revision")
        if (not isinstance(expected_revision, str) or not expected_revision
                or not isinstance(actual_revision, str) or not actual_revision
                or expected_revision != actual_revision):
            changed.append({"id": item["id"], "item_id": bound["item_id"],
                            "expected_revision": expected_revision,
                            "actual_revision": actual_revision})
        elif end_fields := inconsistent_item_end_fields(current):
            changed.append({"id": item["id"], "item_id": bound["item_id"],
                            "reason": "ITEM_TIMING_UNVERIFIED", "fields": end_fields})
        elif "source" in item:
            reason = None
            if not is_known_item_type(current.get("type"), (item["kind"] + "item",)):
                reason = "MEDIA_TYPE_UNVERIFIED"
            elif not _matches_media_source(current, item["source"]):
                reason = "MEDIA_SOURCE_UNVERIFIED"
            elif (type(current.get("layer")) is not int or current["layer"] != item["layer"]
                  or _placement_mismatches(item, current)):
                reason = "MEDIA_PLACEMENT_UNVERIFIED"
            else:
                try:
                    observed_next_frame(current, 0)
                except ValueError:
                    reason = "MEDIA_TIMING_UNVERIFIED"
            if reason is not None:
                changed.append({"id": item["id"], "item_id": bound["item_id"], "reason": reason})
        elif fields := item_content_mismatches(item["kind"], item.get("text"), current,
                                                expected_character=item.get("character")):
            reason = "ITEM_TYPE_UNVERIFIED" if item["kind"] in ("face", "tachie") else "TEXT_CONTENT_UNVERIFIED"
            changed.append({"id": item["id"], "item_id": bound["item_id"],
                            "reason": reason, "fields": fields})
        elif item["kind"] in ("text", "voice", "face", "tachie"):
            try:
                observed_next_frame(current, plan["gap"])
                layer = integer(current.get("layer"), "actual layer")
            except ValueError:
                # Keep the existing diagnostics for unavailable timing.
                continue
            fields = _placement_mismatches(item, current)
            if item["kind"] == "voice" and "length" in fields:
                # The host chooses the duration of synthesized dialogue.
                fields.remove("length")
            if layer != item["layer"]:
                fields.append("layer")
            if fields:
                reason = "TEXT_PLACEMENT_MISMATCH" if "text" in item else "ITEM_PLACEMENT_MISMATCH"
                changed.append({"id": item["id"], "item_id": bound["item_id"],
                                "reason": reason, "fields": fields})
    if changed:
        return {
            "success": False, "error_code": "EDIT_STATE_CONFLICT",
            "error": "Bound items changed or their current state cannot be verified",
            "idempotency_key": plan.get("idempotency_key"),
            "conflicts": changed, "rolled_back": False,
        }
    return None


def verify_applied_items(details, current_items):
    """Compare added and reused items with a fresh, type-safe timeline snapshot."""
    if not isinstance(current_items, list):
        return [{"code": "ITEMS_UNAVAILABLE"}]
    current_by_id = {}
    for item in current_items:
        if isinstance(item, dict) and isinstance(item.get("item_id"), str):
            current_by_id.setdefault(item["item_id"], []).append(item)
    failures = []
    claimed_ids = set()
    for detail in details:
        item_id = detail.get("item_id")
        if not isinstance(item_id, str) or not item_id.strip():
            failures.append({"id": detail["id"], "item_id": item_id, "reason": "ITEM_NOT_UNIQUE"})
            continue
        # Two additions must never be accepted as the same native item even
        # when the host snapshot contains that item exactly once.
        if item_id in claimed_ids:
            failures.append({"id": detail["id"], "item_id": item_id, "reason": "ITEM_REUSED"})
            continue
        claimed_ids.add(item_id)
        matches = current_by_id.get(item_id, [])
        if len(matches) != 1:
            failures.append({"id": detail["id"], "item_id": item_id, "reason": "ITEM_NOT_UNIQUE"})
            continue
        current = matches[0]
        expected = detail.get("result", detail)
        source = detail.get("requested_source_path")
        fields = ("revision", "frame", "layer", "length")
        if not isinstance(expected, dict):
            failures.append({"id": detail["id"], "item_id": item_id,
                             "reason": "STATE_MISMATCH", "fields": list(fields)})
            continue

        def valid(field, value):
            if field == "revision":
                return isinstance(value, str) and bool(value)
            # bool == 1 and 1.0 == 1 in Python, but neither is a valid
            # frame/layer/length readback from the YMM4 timeline API.
            minimum = 1 if field == "length" else 0
            return type(value) is int and minimum <= value <= 2_147_483_647

        mismatches = [field for field in fields
                      if not valid(field, expected.get(field))
                      or not valid(field, current.get(field))
                      or current[field] != expected[field]]
        mismatches.extend(inconsistent_item_end_fields(current))
        if source is not None:
            if not is_known_item_type(current.get("type"), (detail["kind"] + "item",)):
                mismatches.append("type")
            if not _matches_media_source(current, source):
                mismatches.append("source_path")
        mismatches.extend(item_content_mismatches(detail.get("kind"), detail.get("requested_text"), current,
                                                  expected_character=detail.get("requested_character")))
        if mismatches:
            failures.append({"id": detail["id"], "item_id": item_id,
                             "reason": "STATE_MISMATCH", "fields": mismatches})
    return failures


def replay_record(plan, current_items, record):
    if not isinstance(record, dict):
        return None
    if binding_conflict(plan, current_items, record):
        return None
    current_by_id = {item.get("item_id"): item for item in current_items
                     if isinstance(item, dict) and isinstance(item.get("item_id"), str)}
    mapped = bindings_map(record)
    desired = flatten_items(plan)
    if len(mapped) != len(desired):
        return None
    kept = []
    total_frames = max(scene["start_frame"] for scene in plan["scenes"])
    for item in desired:
        bound = mapped.get(item["id"])
        if bound is None or bound["item_id"] not in current_by_id:
            return None
        current = current_by_id[bound["item_id"]]
        try:
            frame = integer(current.get("frame"), "frame")
            layer = integer(current.get("layer"), "layer")
            length = integer(current.get("length"), "length", 1)
            end = integer(frame + length + plan["gap"], "end frame including gap")
        except ValueError as exc:
            return {"success": False, "error_code": "EDIT_VERIFY_FAILED",
                    "error": "適用済みアイテムの配置または実尺を確認できません",
                    "failed_id": item["id"], "item_id": bound["item_id"],
                    "details": str(exc), "added": 0, "rolled_back": False}
        total_frames = max(total_frames, end)
        kept.append({**item, "op": "keep", "item_id": bound["item_id"],
                     "frame": frame, "layer": layer, "length": length,
                     "revision": bound.get("revision"), "reason": "idempotent"})
    return {
        "success": True, "replayed": True, "dry_run": False, "added": 0, "kept": len(kept),
        "ops": kept, "warnings": [], "plan_hash": plan_hash(plan),
        "idempotency_key": record.get("idempotency_key") or plan.get("idempotency_key"),
        "total_frames": total_frames, "item_count": plan["item_count"],
        "rolled_back": False, "atomic_scenes": plan.get("atomic_scenes", True),
        "committed_scenes": [scene["id"] for scene in plan["scenes"]],
        "note": "Same idempotency_key and plan were already applied; nothing was added.",
    }


def _placement_mismatches(item, current):
    return [field for field in ("frame", "length")
            if item[f"{field}_source"] == "explicit" and
            (type(current.get(field)) is not int or current[field] != item[field])]


def inconsistent_item_end_fields(item):
    """Find invalid end-frame evidence while accepting legacy replies that omit it."""
    fields = [field for field in ("endFrame", "end_frame") if field in item]
    if not fields:
        return fields
    try:
        frame = integer(item.get("frame"), "actual frame")
        length = integer(item.get("length"), "actual length", 1)
        end = integer(frame + length, "actual end frame", 1)
    except ValueError:
        return fields
    return [field for field in fields if type(item[field]) is not int or item[field] != end]


def observed_next_frame(item, gap):
    """Return the placement cursor using only the host's actual item timing."""
    frame = integer(item.get("frame"), "actual frame")
    length = integer(item.get("length"), "actual length", 1)
    if inconsistent_item_end_fields(item):
        raise ValueError("reported end frame disagrees with frame and length")
    return integer(frame + length + gap, "next frame")


def diff_plan(plan, current_items=None, bindings=None, character_names=None):
    if current_items is None:
        current_items = []
    if not isinstance(current_items, list):
        raise ValueError("items must be an array")
    names = list(character_names) if character_names else None
    mapped = bindings_map(bindings)
    current_by_id = {item.get("item_id"): item for item in current_items
                     if isinstance(item, dict) and isinstance(item.get("item_id"), str)}
    desired = flatten_items(plan)
    # An earlier operation must not claim a later operation's saved item
    # while trying to recover a missing binding by content.
    reserved = {mapped[item["id"]]["item_id"] for item in desired if item["id"] in mapped}
    fingerprints = [(current, current_fingerprint(current)) for current in current_items
                    if isinstance(current, dict) and isinstance(current.get("item_id"), str)
                    and current["item_id"] not in reserved]
    by_frame = {}
    by_length = {}
    unidentified_media = {}
    for current, fingerprint in fingerprints:
        kind, layer = fingerprint[:2]
        if (kind in {"video", "audio", "image"} and type(layer) is int
                and not is_absolute_media_path(fingerprint[2])):
            unidentified_media.setdefault((kind, layer), []).append(current)
        frame = current.get("frame")
        if type(frame) is int:
            by_frame.setdefault(frame, []).append((current, fingerprint))
        length = current.get("length")
        if type(length) is int:
            by_length.setdefault(length, []).append((current, fingerprint))
    # Protect exact-placement candidates from earlier content-only reuse.
    # Keep all candidates for an ambiguous slot so it remains a conflict.
    constrained = {}
    for item in desired:
        bound = mapped.get(item["id"], {})
        if item["frame_source"] != "explicit" or bound.get("item_id") in current_by_id:
            continue
        wanted = desired_fingerprint(item)
        candidates = [current for current, fingerprint in by_frame.get(item["frame"], ())
                      if fingerprint == wanted and not _placement_mismatches(item, current)]
        if candidates:
            constrained[item["id"]] = candidates
    positioned_ids = {current["item_id"] for candidates in constrained.values() for current in candidates}
    # A specified length is a constraint even when placement is sequential.
    # Exclude the candidates already protected by an explicit frame.
    for item in desired:
        bound = mapped.get(item["id"], {})
        if (item["frame_source"] == "explicit" or item["length_source"] != "explicit"
                or bound.get("item_id") in current_by_id):
            continue
        wanted = desired_fingerprint(item)
        candidates = [current for current, fingerprint in by_length.get(item["length"], ())
                      if fingerprint == wanted and current["item_id"] not in positioned_ids]
        if candidates:
            constrained[item["id"]] = candidates
    constrained_ids = {current["item_id"] for candidates in constrained.values() for current in candidates}
    claimed = set()
    ops = []
    warnings = []
    for item in desired:
        if item["kind"] in {"video", "audio", "image"}:
            if not Path(item["source"]).is_file():
                warnings.append({"code": "SOURCE_UNVERIFIED", "severity": "warning", "id": item["id"],
                                 "message": "MCP側からソースファイルを確認できません。YMM4と同じマシン上の絶対パスか確認してください"})
        if item["kind"] in {"voice", "tachie", "face"} and names is not None and names.count(item["character"]) != 1:
            warnings.append({"code": "CHARACTER_UNKNOWN", "severity": "error", "id": item["id"],
                             "character": item["character"],
                             "message": "キャラ名は一覧から一意の完全一致名を指定してください"})
        bound = mapped.get(item["id"])
        if bound and bound.get("item_id") in current_by_id and bound["item_id"] not in claimed:
            current = current_by_id[bound["item_id"]]
            claimed.add(bound["item_id"])
            ops.append({**item, "op": "keep", "item_id": bound["item_id"],
                        "revision": current.get("revision"), "reason": "binding"})
            continue
        wanted = desired_fingerprint(item)
        if item["kind"] == "voice":
            # Older hosts may only expose the text of an existing voice.
            # A matching line with an unknown speaker could already satisfy
            # this operation. Do not silently add another copy.
            uncertain = []
            for current, fingerprint in fingerprints:
                if (current["item_id"] in claimed or fingerprint[0] != "voice"
                        or fingerprint[1] != item["layer"] or fingerprint[3] != item["text"]):
                    continue
                character = fingerprint[2]
                if isinstance(character, str) and character.strip():
                    continue
                frame = current.get("frame")
                if (item["frame_source"] == "explicit" and type(frame) is int
                        and frame >= 0 and frame != item["frame"]):
                    continue
                uncertain.append(current["item_id"])
            if uncertain:
                warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                                 "reason": "VOICE_CHARACTER_UNAVAILABLE", "id": item["id"],
                                 "candidate_count": len(uncertain),
                                 "candidate_item_ids": uncertain[:20],
                                 "message": "同じレイヤーとセリフの既存音声でキャラ名を確認できません"})
                continue
        fixed_candidates = constrained.get(item["id"])
        matches = fixed_candidates if fixed_candidates is not None else [
            current for current, fingerprint in fingerprints
            if current["item_id"] not in claimed and current["item_id"] not in constrained_ids
            and fingerprint == wanted]
        if fixed_candidates is not None or len(matches) > 1:
            # Explicit coordinates or length can distinguish repeated clips.
            # Estimated or sequential frames cannot identify a clip.
            compatible = [current for current in matches
                          if current["item_id"] not in claimed and not _placement_mismatches(item, current)]
            if len(compatible) == 1:
                matches = compatible
            else:
                warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                                 "id": item["id"], "candidate_count": len(matches),
                                 "candidate_item_ids": [current["item_id"] for current in matches[:20]],
                                 "message": "同じ内容の既存アイテムを計画内の項目に一意に対応付けられません"})
                continue
        if matches:
            match = matches[0]
            claimed.add(match["item_id"])
            mismatches = _placement_mismatches(item, match)
            if mismatches:
                warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                                 "id": item["id"], "item_id": match["item_id"], "fields": mismatches,
                                 "message": "同じ内容の既存アイテムの配置が計画と異なります"})
            ops.append({**item, "op": "keep", "item_id": match["item_id"],
                        "revision": match.get("revision"), "reason": "content"})
            continue
        # An item at a compatible placement may already be the requested
        # clip when the host reports only a label or omits the source path.
        uncertain = [
            current["item_id"]
            for current in unidentified_media.get((item["kind"], item["layer"]), ())
            if not any(type(current.get(field)) is int
                       and current[field] >= (1 if field == "length" else 0)
                       for field in _placement_mismatches(item, current))
        ]
        if uncertain:
            warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                             "reason": "MEDIA_SOURCE_UNAVAILABLE", "id": item["id"],
                             "candidate_count": len(uncertain),
                             "candidate_item_ids": uncertain[:20],
                             "message": "配置が一致する既存アイテムの素材パスを確認できません"})
            continue
        ops.append({**item, "op": "add", "payload": add_payload(item), "reason": "missing"})

    # Every reused item advances the scene cursor. Its host timing must
    # be known before any later sequential placement or scene boundary check.
    for op in ops:
        if op["op"] != "keep":
            continue
        current = current_by_id[op["item_id"]]
        try:
            observed_next_frame(current, plan["gap"])
            integer(current.get("layer"), "actual layer")
        except ValueError:
            reason = "ITEM_TIMING_UNVERIFIED"
            if op["kind"] == "voice":
                reason = "VOICE_TIMING_UNVERIFIED"
            elif "source" in op:
                reason = "MEDIA_TIMING_UNVERIFIED"
            warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                             "reason": reason, "id": op["id"],
                             "item_id": op["item_id"],
                             "message": "再利用するアイテムのレイヤー、開始位置、実尺を確認できません"})

    for current in current_items:
        if isinstance(current, dict) and current.get("item_id") not in claimed:
            warnings.append({"code": "EXTRA_ITEM", "severity": "warning",
                             "item_id": current.get("item_id"),
                             "frame_range": [current.get("frame"), current.get("endFrame") or current.get("end_frame")],
                             "message": "計画に無い既存アイテムは削除しません"})

    scene_ends = explicit_scene_ends(plan)
    for op in ops:
        if op["op"] != "keep" or op["scene_id"] not in scene_ends:
            continue
        overrun = scene_duration_overrun(current_by_id[op["item_id"]], scene_ends[op["scene_id"]], plan["gap"])
        if overrun is not None:
            warnings.append({"code": "CONTENT_STATE_CONFLICT", "severity": "error",
                             "id": op["id"], "item_id": op["item_id"], "scene_id": op["scene_id"],
                             "reason": "SCENE_DURATION_EXCEEDED",
                             "message": "再利用するアイテムの実尺が指定されたシーン尺を超えています",
                             **overrun})

    qa_items = [{"item_id": item["id"], "frame": item["frame"], "layer": item["layer"],
                 "length": item["length"]} for item in desired]
    qa = validate_timeline(qa_items, include_gaps=False)
    for issue in qa.get("issues", []):
        if issue.get("code") == "OVERLAP":
            warnings.append({**issue, "severity": issue.get("severity", "error")})

    error_count = sum(w.get("severity") == "error" for w in warnings)
    return {
        "success": True, "replayed": False, "dry_run": True,
        "added": sum(op["op"] == "add" for op in ops),
        "kept": sum(op["op"] == "keep" for op in ops),
        "ops": ops, "warnings": warnings, "passed": error_count == 0,
        "plan_hash": plan_hash(plan), "idempotency_key": plan.get("idempotency_key"),
        "total_frames": plan["total_frames"], "item_count": plan["item_count"],
        "atomic_scenes": plan.get("atomic_scenes", True),
        "scenes": [{"id": s["id"], "start_frame": s["start_frame"], "end_frame": s["end_frame"],
                    "item_count": len(s["items"])} for s in plan["scenes"]],
        "note": "No timeline edits performed. Voice lengths are estimates until apply.",
    }


def to_edit_state(items, bindings=None):
    if not isinstance(items, list):
        raise ValueError("items must be an array")
    mapped = []
    for item in items:
        if not isinstance(item, dict):
            continue
        mapped.append({
            "id": item.get("item_id"),
            "item_id": item.get("item_id"),
            "revision": item.get("revision"),
            "identity_persistent": item.get("identity_persistent"),
            "type": host_kind(item.get("type")),
            "host_type": item.get("type"),
            "layer": item.get("layer"),
            "frame": item.get("frame"),
            "length": item.get("length"),
            "text": item.get("text"),
            "character": item.get("character"),
            "source": item.get("path") or item.get("source"),
        })
    return {
        "success": True,
        "scenes": [{"id": "timeline", "duration_policy": "fit_content", "items": mapped}],
        "item_count": len(mapped),
        "bindings": bindings_map(bindings),
        "note": "Host timeline has no scene labels; items are returned as one scene.",
    }
