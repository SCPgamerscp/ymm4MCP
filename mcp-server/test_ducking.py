"""Voice-aware BGM keyframe planning and safe dispatch."""
import unittest
from unittest.mock import AsyncMock, patch

import ducking
import server


LIVE_TIMELINE_ID = "timeline:" + "a" * 32
ITEMS = {"timeline_id": LIVE_TIMELINE_ID, "items": [
    {"item_id": "bgm:1", "revision": "r1", "type": "AudioItem", "frame": 0, "length": 100},
    {"item_id": "voice:1", "type": "VoiceItem", "frame": 20, "length": 10},
]}
KEYS = {"success": True, "revision": "r1", "animations": [
    {"prop": "Volume", "keyframes": [{"at": 0, "value": 100.0}]}]}


def mutation_receipts():
    planned = ducking.plan(ITEMS["items"][0], ITEMS["items"][1:], 100)
    keys = [{"at": 0, "value": 100.0}, *planned]
    keys = [{**key, "absolute_frame": key["at"]} for key in keys]
    return [{"success": True, "revision": f"r{i + 2}", "volume_revision": str(i + 1) * 64,
             "keyframes": keys[:i + 2],
             "item_id": "bgm:1", "prop": "Volume", "action": "set", "at": point["at"]}
            for i, point in enumerate(planned)]


class DuckingPlanTests(unittest.TestCase):
    def test_voice_span_creates_attack_hold_and_release(self):
        planned = ducking.plan(ITEMS["items"][0], ITEMS["items"][1:], 100)
        self.assertEqual(planned, [{"at": 15, "value": 100.0}, {"at": 20, "value": 30.0},
                                   {"at": 30, "value": 30.0}, {"at": 40, "value": 100.0}])

    def test_close_spans_merge_and_clipped_end_does_not_restore_early(self):
        bgm = {"frame": 100, "length": 30}
        voice = [{"frame": 95, "length": 10}, {"frame": 110, "length": 30}]
        planned = ducking.plan(bgm, voice, 80, attack_frames=5, release_frames=10)
        self.assertEqual(planned, [{"at": 0, "value": 24.0}])

    def test_short_tail_stays_ducked_through_bgm_end(self):
        bgm = {"frame": 0, "length": 100}
        voices = [{"frame": 85, "length": 10}]
        self.assertEqual(ducking.plan(bgm, voices, 100, release_frames=10),
                         [{"at": 80, "value": 100.0}, {"at": 85, "value": 30.0},
                          {"at": 95, "value": 30.0}])
        self.assertEqual(ducking.plan(bgm, [{"frame": 75, "length": 10}], 100,
                                      release_frames=10)[-1], {"at": 95, "value": 100.0})

    def test_rejects_invalid_ratios_and_items(self):
        for ratio in (0, 1, True, float("nan")):
            with self.subTest(ratio=ratio), self.assertRaises(ValueError):
                ducking.plan(ITEMS["items"][0], ITEMS["items"][1:], 100, ratio=ratio)


class DuckingDispatchTests(unittest.IsolatedAsyncioTestCase):
    async def test_apply_binds_reviewed_curve_and_voice_selection(self):
        bgm, voice = ITEMS["items"]
        # Two voices with identical timing produce the same curve even if the
        # selected ID changes. Selection still controls the guarded edits.
        snapshot = {**ITEMS, "items": [bgm, voice, {**voice, "item_id": "voice:2"}]}
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1",
                "voice_item_ids": ["voice:1"]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[snapshot, KEYS])):
            preview = await server.dispatch(args)
        self.assertTrue(preview["success"], preview)
        self.assertRegex(preview.get("plan_hash", ""), r"^[a-f0-9]{64}$")
        apply = {**args, "dry_run": False, "expected_plan_hash": preview["plan_hash"]}
        for changes, baseline in (
                ({"duck_ratio": 0.5}, KEYS),
                ({"voice_item_ids": ["voice:2"]}, KEYS),
                ({"attack_frames": 6}, KEYS),
                ({"release_frames": 12}, KEYS),
                ({}, {**KEYS, "animations": [{"prop": "Volume", "keyframes": [
                    {"at": 0, "value": 70.0}]}]})):
            with (
                self.subTest(changes=changes, baseline=baseline),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=[snapshot, baseline])) as get,
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post,
            ):
                result = await server.dispatch({**apply, **changes})
                self.assertFalse(result["success"], result)
                self.assertEqual(result["error_code"], "BGM_DUCKING_PLAN_CONFLICT")
                self.assertEqual(result["expected_plan_hash"], preview["plan_hash"])
                self.assertNotEqual(result["actual_plan_hash"], preview["plan_hash"])
                self.assertEqual(result["applied"], [])
                self.assertEqual(get.await_count, 2)
                post.assert_not_awaited()

    async def test_equivalent_ducking_preview_plan_is_accepted(self):
        bgm, voice = ITEMS["items"]
        voices = [voice, {**voice, "item_id": "voice:2", "frame": 40}]
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1",
                "voice_item_ids": ["voice:1", "voice:2"]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {**ITEMS, "items": [bgm, *voices]}, KEYS])):
            preview = await server.dispatch(args)
        self.assertRegex(preview.get("plan_hash", ""), r"^[a-f0-9]{64}$")
        project = {"success": False, "error_code": "PROJECT_SAVE_REQUIRED"}
        with (
            patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {**ITEMS, "items": [*reversed(voices), bgm]}, KEYS, project])) as get,
            patch.object(server, "ymm4_post", new_callable=AsyncMock) as post,
        ):
            result = await server.dispatch({**args, "voice_item_ids": ["voice:2", "voice:1"],
                                            "dry_run": False, "expected_plan_hash": preview["plan_hash"]})
        self.assertEqual(result["error_code"], "PROJECT_SAVE_REQUIRED")
        self.assertEqual(get.await_args.args, ("/project",))
        post.assert_not_awaited()

    async def test_invalid_ducking_plan_hash_is_rejected_before_host_access(self):
        for value in (True, "A" * 64, "a" * 63, "a" * 65):
            with self.subTest(value=value), patch.object(
                    server, "ymm4_get", new_callable=AsyncMock) as get:
                with self.assertRaisesRegex(ValueError, "expected_plan_hash"):
                    await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                           "expected_plan_hash": value})
                get.assert_not_awaited()

    async def test_apply_rejects_another_timeline_with_the_same_reviewed_item_rows(self):
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])):
            preview = await server.dispatch(args)
        changed = {**ITEMS, "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=changed)) as get, \
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({**args, "dry_run": False,
                                            "expected_snapshot_hash": preview["snapshot_hash"]})
        self.assertEqual(result["error_code"], "BGM_DUCKING_SNAPSHOT_CONFLICT")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_apply_refuses_a_missing_timeline_before_creating_a_backup(self):
        legacy = {"items": ITEMS["items"]}
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=legacy)) as get, \
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(args)
        self.assertEqual(result["error_code"], "BGM_DUCKING_TIMELINE_ID_UNAVAILABLE")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_apply_rejects_voice_changes_since_the_reviewed_preview(self):
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])):
            preview = await server.dispatch(args)
        changed = {**ITEMS, "items": [ITEMS["items"][0], {**ITEMS["items"][1], "frame": 22}]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=changed)) as get, \
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({**args, "dry_run": False,
                                            "expected_snapshot_hash": preview["snapshot_hash"]})
        self.assertEqual(result["error_code"], "BGM_DUCKING_SNAPSHOT_CONFLICT")
        self.assertEqual(result["applied"], [])
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_apply_rejects_volume_changes_since_the_reviewed_preview(self):
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])):
            preview = await server.dispatch(args)
        changed = {**KEYS, "animations": [{"prop": "Volume", "keyframes": [
            {"at": 0, "value": 60.0}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, changed])) as get, \
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({
                **args, "dry_run": False, "expected_snapshot_hash": preview["snapshot_hash"],
                "expected_base_volume": preview["base_volume"]})
        self.assertEqual(result["error_code"], "BGM_DUCKING_VOLUME_CONFLICT")
        self.assertEqual(result["expected_base_volume"], 100.0)
        self.assertEqual(result["actual_base_volume"], 60.0)
        self.assertEqual(result["applied"], [])
        self.assertEqual(get.await_count, 2)
        post.assert_not_awaited()

    async def test_invalid_expected_volume_is_rejected_before_host_access(self):
        for value in (True, "100", 0, -1, float("inf"), float("nan"), 10**400):
            with self.subTest(value=value), \
                 patch.object(server, "ymm4_get", new_callable=AsyncMock) as get, \
                 self.assertRaisesRegex(ValueError, "expected_base_volume"):
                await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                       "expected_base_volume": value})
            get.assert_not_awaited()

    async def test_volume_changes_during_checkpoint_stop_all_keyframe_writes(self):
        for keys in ([{"at": 0, "value": 60.0}],
                     [{"at": 0, "value": 100.0}, {"at": 15, "value": 62.0}]):
            changed = {**KEYS, "animations": [{"prop": "Volume", "keyframes": keys}]}
            with self.subTest(keys=keys):
                result = await self._apply_with_checkpoint_readback(changed)
                self.assertEqual(result["error_code"], "BGM_DUCKING_VOLUME_CONFLICT")

    async def test_untrustworthy_checkpoint_readback_stops_all_keyframe_writes(self):
        for readback in (TimeoutError("Volume read timed out"),
                         {**KEYS, "item_id": "bgm:other"}, {**KEYS, "revision": "r2"}):
            with self.subTest(readback=readback):
                result = await self._apply_with_checkpoint_readback(readback)
                self.assertEqual(result["error_code"], "BGM_DUCKING_VOLUME_UNAVAILABLE")

    async def test_active_timeline_is_rechecked_after_checkpoint(self):
        initial = {**ITEMS, "count": 2, "timeline_id": "timeline:" + "a" * 32}
        project = {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp",
                  "project_path": project["projectPath"]}
        for current, code in (
            ({**initial, "timeline_id": "timeline:" + "b" * 32}, "BGM_DUCKING_TIMELINE_CHANGED"),
            ({"items": ITEMS["items"], "count": 2}, "BGM_DUCKING_TIMELINE_ID_UNAVAILABLE"),
            ({**initial, "count": 3}, "BGM_DUCKING_ITEMS_INVENTORY_INCOMPLETE"),
            ({**initial, "success": True, "outcome_unknown": True}, "BGM_DUCKING_ITEMS_UNAVAILABLE"),
            ({**initial, "success": True, "outcome_unknown": 0}, "BGM_DUCKING_ITEMS_UNAVAILABLE"),
        ):
            with self.subTest(code=code):
                gets = [initial, KEYS, project, current, KEYS]
                with (
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                    patch.object(server, "ymm4_post", AsyncMock(return_value=backup)) as post,
                ):
                    result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                                    "dry_run": False})
                post.assert_awaited_once_with("/edits/checkpoint", {
                    "backup": True, "reason": "Before BGM ducking"})
                self.assertEqual(result["error_code"], code)
                self.assertEqual(result["applied"], [])
                self.assertEqual(result["backup_path"], backup["backup_path"])

    async def _apply_with_checkpoint_readback(self, readback):
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"}
        gets = [ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}, ITEMS, readback]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=backup)) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "dry_run": False})
        post.assert_awaited_once_with("/edits/checkpoint", {"backup": True, "reason": "Before BGM ducking"})
        self.assertFalse(result["success"])
        self.assertEqual(result["applied"], [])
        self.assertEqual(result["backup_path"], backup["backup_path"])
        return result

    async def test_incomplete_inventory_cannot_produce_a_ducking_preview(self):
        for count in (0, 3, True, "2"):
            with self.subTest(count=count), patch.object(
                    server, "ymm4_get", AsyncMock(return_value={**ITEMS, "count": count})) as get:
                result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1"})
            self.assertEqual(result["error_code"], "ITEMS_INVENTORY_INCOMPLETE")
            get.assert_awaited_once_with("/items")

    async def test_only_recognized_audio_and_voice_item_types_authorize_ducking(self):
        bgm, voice = ITEMS["items"]
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(return_value={
                "items": [{**bgm, "type": "Other.NotAudioItem"}, voice]})) as get:
            result = await server.dispatch(args)
        self.assertEqual(result["error_code"], "BGM_ITEM_NOT_FOUND")
        get.assert_awaited_once_with("/items")

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"items": [{**bgm, "type": "YukkuriMovieMaker.Items.AudioItem"},
                           {**voice, "type": "Other.NotVoiceItem"}]}, KEYS])):
            result = await server.dispatch(args)
        self.assertTrue(result["success"])
        self.assertEqual(result["voice_count"], 0)
        self.assertEqual(result["keyframes"], [])

    async def test_selected_voice_outside_bgm_rejects_before_keyframe_access(self):
        distant = {"items": [ITEMS["items"][0],
                             {**ITEMS["items"][1], "frame": 100}]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=distant)) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "voice_item_ids": ["voice:1"], "dry_run": False})
        self.assertEqual(result["error_code"], "VOICE_OUTSIDE_BGM")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_automatic_ducking_scopes_long_timelines_to_the_bgm_range(self):
        items = {**ITEMS, "items": [*ITEMS["items"], *[
            {"item_id": f"voice:outside-{i}", "type": "VoiceItem", "frame": 100 + i, "length": 1}
            for i in range(501)
        ]]}
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, KEYS])):
            preview = await server.dispatch(args)
        self.assertEqual(preview["voice_count"], 1)
        self.assertEqual(len(preview["keyframes"]), 4)

        project = {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": project["projectPath"]}
        conflict = {"success": False, "error_code": "BGM_DUCKING_VOICE_CONFLICT", "outcome_unknown": False}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, KEYS, project, items, KEYS])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[backup, conflict])) as post:
            applied = await server.dispatch({**args, "dry_run": False,
                                            "expected_snapshot_hash": preview["snapshot_hash"]})
        self.assertEqual(applied["error_code"], "BGM_DUCKING_VOICE_CONFLICT")
        self.assertEqual(applied["applied"], [])
        self.assertEqual(post.await_args.args[1]["expected_ducking_voices"], {
            "all_voices": True, "overlap_range": {"start_frame": 0, "end_frame": 100},
            "items": [{"item_id": "voice:1", "frame": 20, "length": 10}]})

    async def test_voice_selection_is_fail_closed(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "voice_item_ids": ["missing"]})
        self.assertEqual(result["error_code"], "VOICE_ITEM_NOT_FOUND")
        get.assert_awaited_once()
        post.assert_not_awaited()
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "voice_item_ids": ["voice:1"]})
        self.assertEqual(result["voice_count"], 1)

    async def test_dry_run_reads_only_and_rejects_existing_keys(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1"})
        self.assertTrue(result["dry_run"])
        self.assertEqual(len(result["keyframes"]), 4)
        post.assert_not_awaited()
        custom = {**KEYS, "animations": [{"prop": "Volume", "keyframes": [
            {"at": 0, "value": 100}, {"at": 5, "value": 50}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, custom])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_HAS_EXISTING_KEYFRAMES")
        post.assert_not_awaited()

    async def test_apply_uses_revision_chain_and_verifies(self):
        receipts = mutation_receipts()
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1"}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS])):
            preview = await server.dispatch(args)
        verified = {"success": True, "item_id": "bgm:1", "revision": "r5",
                    "timeline_id": LIVE_TIMELINE_ID,
                    "animations": [{"prop": "Volume", "keyframes": receipts[-1]["keyframes"]}]}
        final_items = {**ITEMS, "items": [{**ITEMS["items"][0], "revision": "r5"}, ITEMS["items"][1]]}
        gets = [ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"},
                ITEMS, KEYS, {**verified, "ducking_inventory": final_items}]
        posts = [{"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"},
                 *receipts]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)) as post:
            result = await server.dispatch({**args, "dry_run": False,
                                            "expected_plan_hash": preview["plan_hash"],
                                            "expected_snapshot_hash": preview["snapshot_hash"],
                                            "expected_base_volume": preview["base_volume"]})
        self.assertTrue(result["verified"])
        self.assertEqual(result["plan_hash"], preview["plan_hash"])
        self.assertEqual([call.args[1]["expected_revision"] for call in post.await_args_list[1:]],
                         ["r1", "r2", "r3", "r4"])
        self.assertEqual([call.args[1].get("expected_volume_revision")
                          for call in post.await_args_list[1:]],
                         [None, *(receipt["volume_revision"] for receipt in receipts[:-1])])
        for mutation in post.await_args_list[1:]:
            self.assertEqual(mutation.args[1]["expected_timeline_id"], LIVE_TIMELINE_ID)

    async def test_apply_verifies_single_precision_volume_through_the_final_readback(self):
        receipts = mutation_receipts()
        # The plugin returns round-trippable decimals for stored Single values.
        for receipt in receipts:
            receipt["keyframes"] = [
                {**key, "value": 12.345678} if key["at"] in (20, 30) else key
                for key in receipt["keyframes"]
            ]
        verified = {"success": True, "item_id": "bgm:1", "revision": "r5",
                    "timeline_id": LIVE_TIMELINE_ID,
                    "animations": [{"prop": "Volume", "keyframes": receipts[-1]["keyframes"]}]}
        final_items = {**ITEMS, "items": [{**ITEMS["items"][0], "revision": "r5"}, ITEMS["items"][1]]}
        project_path = "C:/Projects/episode.ymmp"
        gets = [ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": project_path},
                ITEMS, KEYS, {**verified, "ducking_inventory": final_items}]
        posts = [{"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": project_path},
                 *receipts]
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)) as post):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "duck_ratio": .123456785, "dry_run": False})
        self.assertTrue(result.get("verified"), result)
        self.assertEqual(post.await_count, len(posts))

    async def test_missing_volume_revision_stops_before_the_next_write(self):
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp",
                  "project_path": "C:/Projects/episode.ymmp"}
        project = {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}
        first = mutation_receipts()[0]
        first.pop("volume_revision", None)
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS, project, ITEMS, KEYS])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[backup, first])) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(post.await_count, 2)

    async def test_partial_failure_exposes_backup_and_applied_points(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                 ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}, ITEMS, KEYS])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                 {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"},
                 mutation_receipts()[0],
                 {"success": False, "error_code": "KEYFRAME_METHOD_UNAVAILABLE"}])):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(len(result["applied"]), 1)
        self.assertEqual(result["backup_path"], "C:/backup/cp.ymmp")

    async def test_host_guard_conflict_stops_writes_and_preserves_backup(self):
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"}
        gets = [ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}, ITEMS, KEYS]
        expected = {"all_voices": True, "overlap_range": {"start_frame": 0, "end_frame": 100},
                    "items": [{"item_id": "voice:1", "frame": 20, "length": 10}]}
        for completed in (0, 1):
            for code in ("KEYFRAME_TIMELINE_CHANGED", "BGM_DUCKING_VOICE_CONFLICT", "BGM_DUCKING_PROJECT_CONFLICT",
                         "BGM_DUCKING_VOLUME_CONFLICT", "BGM_DUCKING_GUARD_UNAVAILABLE"):
                conflict = {"success": False, "error_code": code, "outcome_unknown": False}
                posts = [backup, *mutation_receipts()[:completed], conflict]
                with self.subTest(completed=completed, code=code), \
                     patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
                     patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)) as post:
                    result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                                    "dry_run": False})
                self.assertEqual(result["error_code"], code)
                self.assertFalse(result["outcome_unknown"])
                self.assertEqual(result["backup_path"], backup["backup_path"])
                self.assertEqual(len(result["applied"]), completed)
                mutations = [c.args[1] for c in post.await_args_list[1:]]
                self.assertEqual(len(mutations), completed + 1)
                for i, payload in enumerate(mutations):
                    self.assertEqual(payload["action"], "set_ducking_checked")
                    self.assertEqual(payload["expected_ducking_voices"], expected)
                    self.assertEqual(payload["expected_project_path"], "C:/Projects/episode.ymmp")
                    self.assertEqual(payload.get("expected_base_volume"), 100.0 if i == 0 else None)

    async def test_native_guard_sends_only_explicit_voice_selection(self):
        items = {**ITEMS, "items": [*ITEMS["items"],
                           {"item_id": "voice:2", "type": "VoiceItem", "frame": 40, "length": 10}]}
        gets = [items, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}, items, KEYS]
        backup = {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"}
        conflict = {"success": False, "error_code": "BGM_DUCKING_VOLUME_CONFLICT",
                    "outcome_unknown": False}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=[backup, conflict])) as post:
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "voice_item_ids": ["voice:2"], "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_VOLUME_CONFLICT")
        self.assertEqual(result["applied"], [])
        self.assertEqual(post.await_args.args[1]["expected_ducking_voices"], {
            "all_voices": False, "items": [{"item_id": "voice:2", "frame": 40, "length": 10}]})

    async def test_verification_failure_preserves_backup_path(self):
        posts = [{"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"},
                 *mutation_receipts()]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                 ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}, ITEMS, KEYS,
                 TimeoutError("read timed out")])), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_VERIFY_UNKNOWN")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(result["backup_path"], "C:/backup/cp.ymmp")


if __name__ == "__main__":
    unittest.main()
