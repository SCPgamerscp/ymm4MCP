"""Optional optimistic snapshot check for script placement."""
import hashlib
import re

import editplan
import quality_guard
from editing import plan_script
from scene_media import is_known_item_type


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
        mismatches = []
        if not is_known_item_type(item.get("type"), ("voiceitem",)):
            mismatches.append("type")
        observed = item.get("text")
        # Preserve dialogue content and whitespace. Windows can store LF as CRLF.
        if (not isinstance(observed, str) or
                observed.replace("\r\n", "\n") != line["text"].replace("\r\n", "\n")):
            mismatches.append("text")
        if mismatches:
            failures.append({"id": detail["id"], "item_id": detail["item_id"],
                             "reason": "STATE_MISMATCH", "fields": mismatches})
    return failures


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
