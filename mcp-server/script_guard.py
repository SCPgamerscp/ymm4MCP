"""Optional optimistic snapshot check for script placement."""
from bisect import bisect_left
import hashlib
import re

import editplan
import quality_guard
from editing import integer, plan_script
from scene_media import is_known_item_type


def voice_content_mismatches(item, line, *, require_type_and_text=False):
    """Compare dialogue evidence from a write receipt or a live timeline item."""
    mismatches = []
    if (require_type_and_text or "type" in item) and not is_known_item_type(item.get("type"), ("voiceitem",)):
        mismatches.append("type")
    if require_type_and_text or "text" in item:
        observed = item.get("text")
        # Preserve dialogue and whitespace except for the host's CRLF conversion.
        if (not isinstance(observed, str) or
                observed.replace("\r\n", "\n") != line["text"].replace("\r\n", "\n")):
            mismatches.append("text")
    if "character" in item and item["character"] != line["character"]:
        mismatches.append("character")
    return mismatches


def verify_added_lines(receipts, lines, items):
    """Check native voice items against the accepted placement and requested text."""
    details = [{"id": str(index), "op": "add", "item_id": receipt["item_id"], "result": receipt}
               for index, receipt in enumerate(receipts)]
    failures = editplan.verify_applied_items(details, items)
    failed_ids = {failure["id"] for failure in failures}
    items_by_id = {item["item_id"]: item for item in items
                   if isinstance(item, dict) and isinstance(item.get("item_id"), str)}
    for detail, line in zip(details, lines, strict=True):
        if detail["id"] in failed_ids:
            continue
        item = items_by_id[detail["item_id"]]
        mismatches = voice_content_mismatches(item, line, require_type_and_text=True)
        try:
            quality_guard.validate_reported_end_frame(item, "observed voice")
        except ValueError:
            mismatches.append("endFrame")
        if mismatches:
            failures.append({"id": detail["id"], "item_id": detail["item_id"],
                             "reason": "STATE_MISMATCH", "fields": mismatches})
    return failures


def verify_append_placement(receipts, items, *, existing_item_ids, gap):
    """Check the append boundary and overlaps on the requested layers."""
    added_ids = {receipt["item_id"] for receipt in receipts}
    first_frame = receipts[0]["frame"]
    spans_by_layer = {}
    for receipt in receipts:
        start = receipt["frame"]
        spans_by_layer.setdefault(receipt["layer"], []).append(
            (start, start + receipt["length"], receipt["item_id"]))

    for index, item in enumerate(items):
        if not isinstance(item, dict):
            return {"reason": "APPEND_TIMING_UNAVAILABLE", "item_index": index}
        item_id = item.get("item_id")
        if isinstance(item_id, str) and item_id in added_ids:
            continue
        try:
            layer = integer(item.get("layer"), "item layer")
            spans = spans_by_layer.get(layer)
            if spans is None:
                continue
            start = integer(item.get("frame"), "item frame")
            length = integer(item.get("length"), "item length", 1)
            end = integer(start + length, "item end")
            quality_guard.validate_reported_end_frame(item, f"items[{index}]")
        except ValueError:
            return {"reason": "APPEND_TIMING_UNAVAILABLE", "item_id": item_id,
                    "item_index": index}

        # Voice writes advance by their actual lengths, so their spans are
        # sorted and disjoint. Only the last span starting before end matters.
        insertion = bisect_left(spans, end, key=lambda span: span[0])
        if insertion and spans[insertion - 1][1] > start:
            return {"reason": "APPEND_OVERLAP", "item_id": item_id, "layer": layer,
                    "voice_item_id": spans[insertion - 1][2]}
        if isinstance(item_id, str) and item_id in existing_item_ids and end + gap > first_frame:
            return {"reason": "APPEND_ORDER_CHANGED", "item_id": item_id, "layer": layer,
                    "end_frame": end, "required_gap": gap, "first_voice_frame": first_frame}
    return None


async def read_snapshot(get, expected=None, *, expected_timeline_id=None):
    """Check the inventory, including the timeline identity if the host provides it."""
    try:
        snapshot = await get("/items")
    except Exception as exc:
        return None, {"success": False, "error_code": "SNAPSHOT_VERIFY_UNKNOWN", "error": str(exc)}
    failure = quality_guard.timeline_inventory_error(snapshot)
    if failure is not None:
        return None, failure
    if snapshot.get("outcome_unknown", False) is not False:
        return None, {"success": False, "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
    timeline_id = snapshot.get("timeline_id")
    if (expected_timeline_id is not None or "timeline_id" in snapshot) and (
            not isinstance(timeline_id, str) or re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None):
        return None, {"success": False, "error_code": "TIMELINE_ID_UNAVAILABLE",
                      "error": "セリフを追加するタイムラインを確認できません", "added": 0}
    if expected_timeline_id is not None and timeline_id != expected_timeline_id:
        return None, {"success": False, "error_code": "TIMELINE_CHANGED",
                      "error": "確認中にタイムラインが変更されたため編集前に停止しました", "added": 0}
    try:
        for index, item in enumerate(snapshot["items"]):
            if isinstance(item, dict):
                quality_guard.validate_reported_end_frame(item, f"items[{index}]")
    except ValueError as exc:
        return None, {"success": False, "error_code": "ITEMS_UNAVAILABLE",
                      "error": str(exc), "added": 0}
    if expected is not None or timeline_id is not None:
        try:
            items_hash = editplan.snapshot_hash(snapshot["items"])
        except Exception as exc:
            return None, {"success": False, "error_code": "SNAPSHOT_VERIFY_UNKNOWN", "error": str(exc)}
        actual = (hashlib.sha256(f"{timeline_id}:{items_hash}".encode("ascii")).hexdigest()
                  if timeline_id is not None else items_hash)
        # Older clients can still pass an items-only digest. Newly issued
        # preview digests also identify the live timeline when one is known.
        if expected is not None and expected not in (actual, items_hash):
            return None, {"success": False, "error_code": "SNAPSHOT_CONFLICT",
                          "expected_snapshot_hash": expected, "actual_snapshot_hash": actual,
                          "added": 0}
        snapshot = {**snapshot, "snapshot_hash": actual}
    return snapshot, None


async def apply(args, get, add_script):
    expected = args.get("expected_snapshot_hash")
    if expected is None:
        return await add_script(args)
    if not isinstance(expected, str) or re.fullmatch(r"[0-9a-f]{64}", expected) is None:
        raise ValueError("expected_snapshot_hash must be a lowercase SHA-256 hex digest")
    # Planning requires dry_run=True, but snapshot preflight must also validate
    # real writes without changing the arguments sent to the host.
    plan_script({**args, "dry_run": True})  # Side-effect-free input validation.
    snapshot, failure = await read_snapshot(get, expected)
    if failure is not None:
        return failure
    # Recheck inside add_script after character/FPS/append preflight, immediately
    # before its first voice write. The first check alone can become stale there.
    guards = {"expected_snapshot": expected}
    if "timeline_id" in snapshot:
        guards["expected_timeline_id"] = snapshot["timeline_id"]
    result = await add_script(args, **guards)
    # A malformed or contradictory result cannot certify a successful write.
    if (not isinstance(result, dict) or
            (result.get("success") is not True and result.get("success") is not False) or
            (result.get("success") is True
             and ("error" in result or "error_code" in result))):
        return {"success": False, "error_code": "SCRIPT_RESULT_INVALID",
                "error": "Script host returned a malformed or contradictory result"}
    # A failed dry run must not be decorated with a trusted snapshot marker.
    if result["success"] is True and args.get("dry_run"):
        return {**result, "snapshot_hash": snapshot["snapshot_hash"]}
    return result
