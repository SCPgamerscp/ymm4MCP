"""A tachie jump should plan safely and verify all applied keyframes."""
import unittest
from unittest.mock import AsyncMock, patch

import server

ITEMS = {"success": True, "items": [{"item_id": "tachie:1", "type": "TachieItem",
                                      "revision": "r1", "length": 100}]}
Y = {"success": True, "revision": "r1", "item_id": "tachie:1", "animations": [
    {"prop": "Y", "keyframes": [{"at": 0, "value": 100}]}]}


def write_response(revision, prop, point):
    return {"success": True, "revision": revision, "item_id": "tachie:1",
            "prop": prop, "at": point["at"], "action": "set"}


class JumpTests(unittest.IsolatedAsyncioTestCase):
    async def test_reaction_can_start_at_voice_frame_relative_to_tachie(self):
        items = {"success": True, "items": [
            {**ITEMS["items"][0], "frame": 100},
            {"item_id": "voice:1", "type": "VoiceItem", "frame": 120, "length": 30}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, Y])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "voice_item_id": "voice:1", "at": 3})
        self.assertEqual(result["at"], 23)
        self.assertEqual(result["keyframes"][0]["at"], 23)
        post.assert_not_awaited()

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
            {"prop": "X", "keyframes": [{"at": 0, "value": 100}, {"at": 3, "value": 120}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, x])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_HAS_EXISTING_X_KEYFRAMES")
        post.assert_not_awaited()

    async def test_shake_applies_five_x_keys_with_revision_chain(self):
        x = {**Y, "animations": [
            {"prop": "X", "keyframes": [{"at": 0, "value": 100}]}]}
        points = [{"at": at, "value": value} for at, value in
                  [(20, 100), (22, 125), (24, 75), (26, 125), (28, 100)]]
        checked = {**Y, "revision": "r6", "animations": [
            {"prop": "X", "keyframes": [{"at": 0, "value": 100}, *points]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                ITEMS, x, {"success": True, "isSaved": True}, checked])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 {"success": True, "backup_path": "C:/backup.ymmp"},
                 *(write_response(f"r{i}", "X", point) for i, point in enumerate(points, 2))])) as post:
            result = await server.dispatch({"action": "shake_tachie", "item_id": "tachie:1",
                                            "at": 20, "duration_frames": 8,
                                            "shake_distance": 25, "dry_run": False})
        self.assertTrue(result["verified"])
        self.assertEqual(result["revision"], "r6")
        self.assertEqual([call.args[1]["expected_revision"] for call in post.await_args_list[1:]],
                         ["r1", "r2", "r3", "r4", "r5"])
        self.assertTrue(all(call.args[1]["prop"] == "X" for call in post.await_args_list[1:]))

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
        existing = {**Y, "animations": [{"prop": "Y", "keyframes": [
            {"at": 0, "value": 100}, {"at": 5, "value": 50}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, existing])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "dry_run": False})
        self.assertEqual(result["error_code"], "TACHIE_HAS_EXISTING_Y_KEYFRAMES")
        post.assert_not_awaited()

    async def test_applies_with_backup_revision_chain_and_verification(self):
        points = [{"at": 20, "value": 100}, {"at": 26, "value": 60}, {"at": 32, "value": 100}]
        checked = {**Y, "revision": "r4", "animations": [
            {"prop": "Y", "keyframes": [{"at": 0, "value": 100}, *points]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, Y, {
                "success": True, "isSaved": True}, checked])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 {"success": True, "backup_path": "C:/backup.ymmp"},
                 *(write_response(f"r{i}", "Y", point) for i, point in enumerate(points, 2))])) as post:
            result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                            "at": 20, "dry_run": False})
        self.assertTrue(result["verified"])
        self.assertEqual(result["revision"], "r4")
        self.assertEqual([call.args[1]["expected_revision"] for call in post.await_args_list[1:]],
                         ["r1", "r2", "r3"])

    async def test_final_readback_must_match_exactly_one_complete_axis_on_the_target(self):
        points = [{"at": 0, "value": 100}, {"at": 20, "value": 100},
                  {"at": 26, "value": 60}, {"at": 32, "value": 100}]
        correct = {**Y, "item_id": "tachie:1", "revision": "r4",
                   "animations": [{"prop": "Y", "keyframes": points}]}
        variants = (
            {**correct, "item_id": "tachie:other"},
            {**correct, "outcome_unknown": True},
            {**correct, "animations": correct["animations"] * 2},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                *points, {"at": 28, "value": 75}]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [*points, points[1]]}]},
            {**correct, "animations": [{"prop": "Y", "keyframes": [
                {**points[0], "at": False}, *points[1:]]}]},
        )
        for checked in variants:
            receipts = [write_response(f"r{i}", "Y", point) for i, point in enumerate(points[1:], 2)]
            with (self.subTest(checked=checked),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, Y, {"success": True, "isSaved": True}, checked])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      {"success": True, "backup_path": "C:/backup.ymmp"}, *receipts]))):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "at": 20, "dry_run": False})
                self.assertEqual(result["error_code"], "TACHIE_JUMP_VERIFY_FAILED")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["applied"], points[1:])
                self.assertEqual(result["backup_path"], "C:/backup.ymmp")

    async def test_wrong_write_reply_stops_before_the_next_tachie_key(self):
        first_point = {"at": 20, "value": 100}
        first = write_response("r2", "Y", first_point)
        second = write_response("r3", "Y", {"at": 26})
        for extra in ({"item_id": "tachie:other"}, {"prop": "X"}, {"action": "remove"},
                      {"at": 28}, {"revision": "r1"}, {"outcome_unknown": True}):
            with (self.subTest(extra=extra),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, Y, {"success": True, "isSaved": True}])),
                  patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                      {"success": True, "backup_path": "C:/backup.ymmp"}, first, {**second, **extra}])) as post):
                result = await server.dispatch({"action": "jump_tachie", "item_id": "tachie:1",
                                                "at": 20, "dry_run": False})
                self.assertEqual(result["error_code"], "TACHIE_JUMP_PARTIAL")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["applied"], [first_point])
                self.assertEqual(post.await_count, 3)


if __name__ == "__main__":
    unittest.main()
