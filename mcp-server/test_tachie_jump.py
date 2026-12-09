"""A tachie jump should plan safely and verify all applied keyframes."""
import struct
import unittest
from unittest.mock import AsyncMock, patch

import server

TIMELINE = "timeline:" + "1" * 32
OTHER_TIMELINE = "timeline:" + "2" * 32
PROJECT = {"success": True, "isSaved": True, "projectPath": "C:/project.ymmp",
           "timeline_id": TIMELINE}
CHECKPOINT = {"success": True, "project_path": PROJECT["projectPath"], "backup_path": "C:/backup.ymmp"}
ITEMS = {"success": True, "timeline_id": TIMELINE, "items": [{"item_id": "tachie:1", "type": "TachieItem",
                                      "revision": "r1", "frame": 100, "length": 100}]}
Y = {"success": True, "timeline_id": TIMELINE, "supports_expected_timeline_id": True,
     "supports_tachie_voice_anchor": True,
     "revision": "r1", "item_id": "tachie:1", "animations": [
    {"prop": "Y", "keyframes": [{"at": 0, "absolute_frame": 100, "value": 100}]}]}


def absolute_keys(points):
    return [{**point, "absolute_frame": 100 + point["at"]} for point in points]


def write_response(revision, prop, point):
    return {"success": True, "revision": revision, "item_id": "tachie:1",
            "prop": prop, "at": point["at"], "action": "set"}


def voice_items(frame):
    return {**ITEMS, "count": 2, "items": [
        {**ITEMS["items"][0], "frame": 100},
        {"item_id": "voice:1", "type": "VoiceItem", "frame": frame, "length": 30},
    ]}


class JumpTests(unittest.IsolatedAsyncioTestCase):
    async def test_reaction_can_start_at_voice_frame_relative_to_tachie(self):
        items = voice_items(120)
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, Y])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "voice:1", "at": 3})
        self.assertEqual(result["at"], 23)
        self.assertEqual(result["keyframes"][0]["at"], 23)
        post.assert_not_awaited()

    async def test_voice_moved_during_backup_blocks_keyframe_writes(self):
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  voice_items(120), Y, PROJECT, voice_items(125)])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=CHECKPOINT)) as post):
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "voice:1", "dry_run": False})
        self.assertEqual(result.get("error_code"), "TACHIE_VOICE_TIMING_CHANGED")
        self.assertEqual(result["applied"], [])
        self.assertEqual(result["backup_path"], CHECKPOINT["backup_path"])
        post.assert_awaited_once_with("/edits/checkpoint", {"backup": True, "reason": "Before tachie jump"})

    async def test_final_curve_cannot_certify_reaction_when_voice_timing_changed(self):
        points = [{"at": 20, "value": 100}, {"at": 26, "value": 60}, {"at": 32, "value": 100}]
        checked = {**Y, "revision": "r4", "animations": [
            {"prop": "Y", "keyframes": absolute_keys([{"at": 0, "value": 100}, *points])}]}
        initial = voice_items(120)

        async def get(path):
            nonlocal items_reads
            if path == "/items":
                items_reads += 1
                return final if items_reads == 3 else initial
            if path == "/project":
                return PROJECT
            return checked if post.await_count > 1 else Y

        for final, error in (
                (initial, None), (voice_items(125), "TACHIE_VOICE_TIMING_CHANGED"),
                ({**initial, "count": 3}, "TACHIE_VOICE_TIMING_UNAVAILABLE"),
                ({**initial, "timeline_id": OTHER_TIMELINE}, "TACHIE_TIMELINE_CHANGED")):
            items_reads = 0
            with (self.subTest(final=final),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=get)),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      CHECKPOINT,
                      *(write_response(f"r{i}", "Y", point) for i, point in enumerate(points, 2))
                  ])) as post):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "voice_item_id": "voice:1", "dry_run": False})
                self.assertEqual(result.get("error_code"), error)
                self.assertEqual(result.get("verified", False), error is None)
                self.assertEqual(result["backup_path"], CHECKPOINT["backup_path"])
                self.assertEqual(result["applied"], points)
                if error:
                    self.assertTrue(result["outcome_unknown"])

    async def test_voice_move_between_writes_stops_at_the_next_guarded_key(self):
        first_point = {"at": 20, "value": 100}
        voice_frame = 120
        native_writes = []

        async def send(path, payload):
            nonlocal voice_frame
            if path == "/edits/checkpoint":
                return CHECKPOINT
            if payload["action"] == "set_tachie_voice_checked":
                if payload["expected_voice_item_id"] != "voice:1" or payload["expected_voice_frame"] != voice_frame:
                    return {"success": False, "error_code": "TACHIE_VOICE_TIMING_CHANGED",
                            "outcome_unknown": False}
            native_writes.append(payload["at"])
            voice_frame = 125
            return write_response(f"r{len(native_writes) + 1}", "Y", payload)

        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  voice_items(120), Y, PROJECT, voice_items(120), Y])),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=send)) as post):
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "voice:1", "dry_run": False})
        self.assertEqual(result.get("error_code"), "TACHIE_VOICE_TIMING_CHANGED")
        self.assertEqual(native_writes, [20])
        self.assertEqual(post.await_count, 3)
        self.assertEqual(result["applied"], [first_point])
        self.assertEqual(result["backup_path"], CHECKPOINT["backup_path"])
        self.assertIs(result["outcome_unknown"], False)

    async def test_missing_native_voice_guard_stops_before_backup(self):
        keys = {**Y, "supports_tachie_voice_anchor": False}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  voice_items(120), keys, PROJECT, voice_items(120)])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=CHECKPOINT)) as post):
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "voice:1", "dry_run": False})
        self.assertEqual(result.get("error_code"), "TACHIE_VOICE_GUARD_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_backup_path_cannot_alias_original_project(self):
        checkpoint = {**CHECKPOINT, "backup_path": r"c:\PROJECT.ymmp"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y, PROJECT])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=checkpoint)) as post):
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result.get("error_code"), "TACHIE_BACKUP_REQUIRED")
        post.assert_awaited_once_with("/edits/checkpoint", {"backup": True, "reason": "Before tachie jump"})

    async def test_missing_voice_stops_before_keyframe_lookup(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "missing", "dry_run": False})
        self.assertEqual(result["error_code"], "VOICE_ITEM_NOT_FOUND")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_shake_uses_x_axis_and_bounded_five_point_pattern(self):
        x = {**Y, "animations": [
            {"prop": "X", "keyframes": [{"at": 0, "value": 100}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, x])) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "at": 20, "duration_frames": 8, "shake_distance": 25})
        self.assertEqual(result["keyframes"], [
            {"at": 20, "value": 100}, {"at": 22, "value": 125},
            {"at": 24, "value": 75}, {"at": 26, "value": 125},
            {"at": 28, "value": 100}])
        self.assertIn("prop=X", get.await_args_list[1].args[0])
        post.assert_not_awaited()

    async def test_shake_rejects_existing_x_animation(self):
        x = {**Y, "animations": [
            {"prop": "X", "keyframes": absolute_keys([{"at": 0, "value": 100}, {"at": 3, "value": 120}])}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, x])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_HAS_EXISTING_X_KEYFRAMES")
        post.assert_not_awaited()

    async def test_shake_applies_five_x_keys_with_revision_chain(self):
        x = {**Y, "animations": [
            {"prop": "X", "keyframes": absolute_keys([{"at": 0, "value": 100}])}]}
        points = [{"at": at, "value": value} for at, value in
                  [(20, 100), (22, 125), (24, 75), (26, 125), (28, 100)]]
        checked = {**Y, "revision": "r6", "animations": [
            {"prop": "X", "keyframes": absolute_keys([{"at": 0, "value": 100}, *points])}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                ITEMS, x, PROJECT, checked])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 CHECKPOINT,
                 *(write_response(f"r{i}", "X", point) for i, point in enumerate(points, 2))])) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "at": 20, "duration_frames": 8,
                                            "shake_distance": 25, "dry_run": False})
        self.assertTrue(result["verified"])
        self.assertEqual(result["revision"], "r6")
        self.assertEqual([call.args[1]["expected_revision"] for call in post.await_args_list[1:]],
                         ["r1", "r2", "r3", "r4", "r5"])
        self.assertTrue(all(call.args[1]["prop"] == "X" for call in post.await_args_list[1:]))
        self.assertTrue(all(call.args[1].get("expected_timeline_id") == TIMELINE
                            for call in post.await_args_list[1:]))
        self.assertEqual(result["timeline_id"], TIMELINE)

    async def test_dry_run_plans_without_mutation(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y])) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "at": 20, "duration_frames": 12, "jump_height": 40})
        self.assertEqual(result["keyframes"], [{"at": 20, "value": 100},
                                               {"at": 26, "value": 60},
                                               {"at": 32, "value": 100}])
        self.assertEqual(get.await_count, 2)
        post.assert_not_awaited()

    async def test_existing_y_animation_stops_before_mutation(self):
        existing = {**Y, "animations": [{"prop": "Y", "keyframes":
            absolute_keys([{"at": 0, "value": 100}, {"at": 5, "value": 50}])}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, existing])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_HAS_EXISTING_Y_KEYFRAMES")
        post.assert_not_awaited()

    async def test_applies_with_backup_revision_chain_and_verification(self):
        points = [{"at": 20, "value": 100}, {"at": 26, "value": 60}, {"at": 32, "value": 100}]
        checked = {**Y, "revision": "r4", "animations": [
            {"prop": "Y", "keyframes": absolute_keys([{"at": 0, "value": 100}, *points])}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y, PROJECT, checked])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 CHECKPOINT,
                 *(write_response(f"r{i}", "Y", point) for i, point in enumerate(points, 2))])) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "at": 20, "dry_run": False})
        self.assertTrue(result["verified"])
        self.assertEqual(result["revision"], "r4")
        self.assertEqual([call.args[1]["expected_revision"] for call in post.await_args_list[1:]],
                         ["r1", "r2", "r3"])
        self.assertTrue(all(call.args[1].get("expected_timeline_id") == TIMELINE
                            for call in post.await_args_list[1:]))

    async def test_reaction_rejects_a_stale_preview_timeline_before_backup(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y, PROJECT])) as get, \
             patch.object(server, "ymm4_post", AsyncMock(return_value={})) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False, "expected_timeline_id": OTHER_TIMELINE})
        self.assertEqual(result["error_code"], "TACHIE_TIMELINE_CHANGED")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_reaction_rejects_mismatched_or_unguarded_keyframe_readback(self):
        for state, code in (
            ({**Y, "timeline_id": OTHER_TIMELINE}, "TACHIE_KEYFRAMES_UNAVAILABLE"),
            ({**Y, "supports_expected_timeline_id": False}, "TACHIE_TIMELINE_GUARD_UNAVAILABLE"),
        ):
            with self.subTest(state=state), \
                 patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, state, PROJECT])) as get, \
                 patch.object(server, "ymm4_post", AsyncMock(return_value={})) as post:
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "dry_run": False})
                self.assertEqual(result["error_code"], code)
                self.assertEqual(get.await_count, 2)
                post.assert_not_awaited()

    async def test_reaction_rejects_a_backup_from_a_different_project(self):
        other_checkpoint = {**CHECKPOINT, "project_path": "C:/different.ymmp"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y, PROJECT])), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=other_checkpoint)) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_BACKUP_REQUIRED")
        post.assert_awaited_once_with("/edits/checkpoint", {"backup": True, "reason": "Before tachie jump"})

    async def test_project_timeline_switch_stops_before_creating_backup(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                ITEMS, Y, {**PROJECT, "timeline_id": OTHER_TIMELINE}])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_TIMELINE_CHANGED")
        post.assert_not_awaited()

    async def test_legacy_host_can_plan_but_cannot_mutate_without_timeline_identity(self):
        items = {name: value for name, value in ITEMS.items() if name != "timeline_id"}
        keys = {name: value for name, value in Y.items()
                if name not in ("timeline_id", "supports_expected_timeline_id")}
        keys["animations"] = [{"prop": "Y", "keyframes": [{"at": 0, "value": 100}]}]
        request = {"action": "jump_tachie", "item_id": "tachie:1", "at": 20}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, keys, items])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            self.assertTrue((await server.dispatch(request))["dry_run"])
            result = await server.dispatch({**request, "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_TIMELINE_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_final_readback_must_match_exactly_one_complete_axis_on_the_target(self):
        points = [{"at": 0, "value": 100}, {"at": 20, "value": 100},
                  {"at": 26, "value": 60}, {"at": 32, "value": 100}]
        keys = absolute_keys(points)
        correct = {**Y, "item_id": "tachie:1", "revision": "r4",
                   "animations": [{"prop": "Y", "keyframes": keys}]}
        variants = (
            {**correct, "item_id": "tachie:other"},
            {**correct, "timeline_id": OTHER_TIMELINE},
            {**correct, "outcome_unknown": True},
            {**correct, "animations": correct["animations"] * 2},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                *keys, *absolute_keys([{"at": 28, "value": 75}])]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [*keys, keys[1]]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                {**keys[0], "at": False}, *keys[1:]]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                {**key, "absolute_frame": key["absolute_frame"] + 5} for key in keys]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [points[0], *keys[1:]]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                *keys[:1], {**keys[1], "absolute_frame": 120.0}, *keys[2:]]}]},
        )
        for checked in variants:
            receipts = [write_response(f"r{i}", "Y", point) for i, point in enumerate(points[1:], 2)]
            with (self.subTest(checked=checked),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, Y, PROJECT, checked])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      CHECKPOINT, *receipts]))):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "at": 20, "dry_run": False})
                self.assertEqual(result["error_code"], "TACHIE_JUMP_VERIFY_FAILED")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["applied"], points[1:])
                self.assertEqual(result["backup_path"], "C:/backup.ymmp")

    async def test_reaction_readback_accepts_single_precision_without_accepting_no_motion(self):
        baseline = 1024.0
        initial = {**Y, "animations": [{"prop": "Y", "keyframes": absolute_keys([
            {"at": 0, "value": baseline}])}]}
        for height, expected in ((0.1, True), (0.0000001, False)):
            points = [{"at": 20, "value": baseline},
                      {"at": 26, "value": baseline - height},
                      {"at": 32, "value": baseline}]
            keys = absolute_keys([{"at": 0, "value": baseline}, *points])
            for key in keys:
                key["value"] = struct.unpack("!f", struct.pack("!f", key["value"]))[0]
            checked = {**Y, "revision": "r4", "animations": [{"prop": "Y", "keyframes": keys}]}
            receipts = [write_response(f"r{i}", "Y", point) for i, point in enumerate(points, 2)]
            with (self.subTest(height=height),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, initial, PROJECT, checked])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[CHECKPOINT, *receipts]))):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "at": 20, "jump_height": height, "dry_run": False})
                self.assertEqual(result.get("verified", False), expected, result)
                if not expected:
                    self.assertEqual(result["error_code"], "TACHIE_JUMP_VERIFY_FAILED")

    async def test_reaction_rejects_keyframes_at_a_different_absolute_origin_before_backup(self):
        shifted = {**Y, "animations": [{"prop": "Y", "keyframes": [
            {"at": 0, "value": 100, "absolute_frame": 105}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, shifted, PROJECT])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "at": 20, "dry_run": False})
        self.assertEqual(result.get("error_code"), "TACHIE_KEYFRAMES_UNAVAILABLE", result)
        post.assert_not_awaited()

    async def test_wrong_write_reply_stops_before_the_next_tachie_key(self):
        first_point = {"at": 20, "value": 100}
        first = write_response("r2", "Y", first_point)
        second = write_response("r3", "Y", {"at": 26})
        for extra in ({"item_id": "tachie:other"}, {"prop": "X"}, {"action": "remove"},
                      {"at": 28}, {"revision": "r1"}, {"outcome_unknown": True}):
            with (self.subTest(extra=extra),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, Y, PROJECT])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      CHECKPOINT, first, {**second, **extra}])) as post):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "at": 20, "dry_run": False})
                self.assertEqual(result["error_code"], "TACHIE_JUMP_PARTIAL")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["applied"], [first_point])
                self.assertEqual(post.await_count, 3)


if __name__ == "__main__":
    unittest.main()
