"""BGM ducking item identity, host echo, and revision-chain regressions (#61)."""
import unittest
from unittest.mock import AsyncMock, patch

import ducking
import server


BGM = {"item_id": "bgm:1", "revision": "r1", "type": "AudioItem",
       "frame": 0, "length": 100}
VOICE = {"item_id": "voice:1", "revision": "v1", "type": "VoiceItem",
         "frame": 20, "length": 10}
ITEMS = {"timeline_id": "timeline:" + "a" * 32, "items": [BGM, VOICE]}
FINAL_ITEMS = {**ITEMS, "items": [{**BGM, "revision": "r5"}, VOICE]}
KEYS = {"success": True, "revision": "r1", "item_id": "bgm:1",
        "animations": [{"prop": "Volume", "keyframes": [{"at": 0, "value": 100.0}]}]}
BACKUP = {"success": True, "backup_path": "C:/backup/cp.ymmp", "project_path": "C:/Projects/episode.ymmp"}


def readback(item_id="bgm:1"):
    points = ducking.plan(BGM, [VOICE], 100.0)
    report = {"success": True, "revision": "r5", "timeline_id": ITEMS["timeline_id"], "animations": [
        {"prop": "Volume", "keyframes": [{"at": 0, "value": 100.0, "absolute_frame": 0}, *[{**point, "absolute_frame": point["at"]} for point in points]]}]}
    if item_id is not None:
        report["item_id"] = item_id
    return report


def mutation_receipts():
    keys = readback()["animations"][0]["keyframes"]
    return [{"success": True, "revision": f"r{i + 2}", "volume_revision": str(i + 1) * 64,
             "item_id": "bgm:1",
             "prop": "Volume", "action": "set", "at": key["at"],
             "keyframes": keys[:i + 2]}
            for i, key in enumerate(keys[1:])]


class ReadbackItemIdentityTests(unittest.TestCase):
    def test_correct_item_identity_verifies(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        self.assertTrue(ducking.verify_keyframes(
            readback(), "r5", points, 100.0, expected_item_id="bgm:1"))

    def test_wrong_item_identity_never_verifies(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        self.assertFalse(ducking.verify_keyframes(
            readback("bgm:other"), "r5", points, 100.0, expected_item_id="bgm:1"))

    def test_missing_item_identity_never_verifies(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        self.assertFalse(ducking.verify_keyframes(
            readback(None), "r5", points, 100.0, expected_item_id="bgm:1"))

    def test_invalid_expected_identity_is_rejected(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        for value in (" bgm:1", "bgm:1\x00", "x" * 1025):
            with self.subTest(value=repr(value)[:30]):
                self.assertFalse(ducking.verify_keyframes(
                    readback(), "r5", points, 100.0, expected_item_id=value))

    def test_final_absolute_frame_mismatch_is_rejected(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        report = readback()
        report["animations"][0]["keyframes"][1]["absolute_frame"] = 999
        self.assertFalse(ducking.verify_keyframes(
            report, "r5", points, 100.0, expected_item_id="bgm:1",
            expected_start_frame=0))

    def test_correct_absolute_frame_metadata_verifies(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        report = readback()
        for key in report["animations"][0]["keyframes"]:
            key["absolute_frame"] = key["at"]
        self.assertTrue(ducking.verify_keyframes(
            report, "r5", points, 100.0, expected_item_id="bgm:1",
            expected_start_frame=0))


class DuckingHostIdentityTests(unittest.IsolatedAsyncioTestCase):
    async def test_inconsistent_initial_end_frame_stops_before_keyframe_access(self):
        for items in ([{**BGM, "endFrame": 99}, VOICE],
                      [BGM, {**VOICE, "endFrame": 30, "end_frame": 31}],
                      [BGM, {**VOICE, "endFrame": 30.0}]):
            for dry_run in (True, False):
                with (self.subTest(items=items, dry_run=dry_run),
                      patch.object(server, "ymm4_get", AsyncMock(
                          side_effect=[{**ITEMS, "items": items}, KEYS, {"success": False}])) as get,
                      patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                    result = await server.dispatch({
                        "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": dry_run})
                    self.assertEqual(result.get("error_code"), "VOICE_TIMING_UNAVAILABLE")
                    get.assert_awaited_once_with("/items")
                    post.assert_not_awaited()

    async def test_baseline_from_another_timeline_does_not_produce_a_plan(self):
        wrong = {**KEYS, "timeline_id": "timeline:" + "b" * 32}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, wrong])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1"})
        self.assertEqual(result["error_code"], "BGM_KEYFRAMES_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_oversized_snapshot_fails_before_keyframe_query(self):
        items = {"items": [BGM, VOICE] + [
            {"item_id": f"text:{i}", "type": "TextItem"} for i in range(9999)]}
        with (patch.object(server, "ymm4_get", AsyncMock(return_value=items)) as get,
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1"})
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_initial_keyframe_response_for_other_item_fails_closed(self):
        wrong = {**KEYS, "item_id": "bgm:other"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, wrong])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_KEYFRAMES_UNAVAILABLE")
        post.assert_not_awaited()


    async def test_initial_keyframe_wrong_timeline_frame_is_rejected(self):
        wrong = {**KEYS, "frame": 7}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, wrong])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_KEYFRAMES_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_initial_keyframe_wrong_layer_is_rejected(self):
        items = {**ITEMS, "items": [{**BGM, "layer": 3}, VOICE]}
        wrong = {**KEYS, "layer": 4}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[items, wrong])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_KEYFRAMES_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_initial_baseline_absolute_frame_mismatch_is_rejected(self):
        for absolute in (1, False, "0"):
            wrong = {**KEYS, "animations": [
                {"prop": "Volume", "keyframes": [
                    {"at": 0, "value": 100.0, "absolute_frame": absolute}]}]}
            with (self.subTest(absolute=repr(absolute)),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, wrong])),
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({
                    "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
            self.assertEqual(result["error_code"], "BGM_VOLUME_UNSUPPORTED")
            post.assert_not_awaited()

    async def test_initial_baseline_absolute_frame_matches_bgm(self):
        state = {**KEYS, "animations": [
            {"prop": "Volume", "keyframes": [
                {"at": 0, "value": 100.0, "absolute_frame": 0}]}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, state])):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1"})
        self.assertTrue(result["success"])
        self.assertTrue(result["dry_run"])

    async def test_backup_must_not_alias_active_project(self):
        project = {"success": True, "isSaved": True,
                   "projectPath": "C:\\\\BACKUP\\\\CP.YMMP"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS, project])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=BACKUP)) as post,
              patch.object(server.quality_guard, "verify_snapshot",
                           new_callable=AsyncMock) as guard):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_BACKUP_REQUIRED")
        self.assertEqual(post.await_count, 1)
        guard.assert_not_awaited()

    async def test_project_timeline_switch_does_not_create_a_ducking_backup(self):
        project = {"success": True, "isSaved": True, "projectPath": BACKUP["project_path"]}
        for observed in ("timeline:" + "b" * 32, None):
            with (self.subTest(observed=observed),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, KEYS, {**project, "timeline_id": observed}])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value={})) as post):
                result = await server.dispatch({
                    "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
                self.assertEqual(result["error_code"], "BGM_DUCKING_PROJECT_CONFLICT")
                self.assertEqual(result["applied"], [])
                post.assert_not_awaited()

    async def test_save_as_after_the_baseline_read_does_not_create_a_backup(self):
        project = {"success": True, "isSaved": True, "projectPath": BACKUP["project_path"],
                   "timeline_id": ITEMS["timeline_id"]}
        baseline = {**KEYS, "project_path": "C:/Projects/original.ymmp"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, baseline, project])),
              patch.object(server, "ymm4_post", AsyncMock(return_value={})) as post):
            result = await server.dispatch({
                "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_PROJECT_CONFLICT")
        post.assert_not_awaited()

    async def test_a_backup_from_another_project_cannot_authorize_ducking(self):
        project = {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}
        for path, code in (("C:/Projects/other.ymmp", "BGM_DUCKING_PROJECT_CONFLICT"),
                           (None, "BGM_DUCKING_PROJECT_UNAVAILABLE")):
            with (self.subTest(path=path),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS, project])),
                  patch.object(server, "ymm4_post", AsyncMock(
                      return_value={**BACKUP, "project_path": path})) as post,
                  patch.object(server.quality_guard, "verify_snapshot",
                               new_callable=AsyncMock) as guard):
                result = await server.dispatch(
                    {"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
            self.assertEqual(result["error_code"], code)
            self.assertEqual(result["applied"], [])
            self.assertEqual(result["backup_path"], BACKUP["backup_path"])
            self.assertEqual(post.await_count, 1)
            guard.assert_not_awaited()

    async def test_saved_project_without_identity_does_not_request_backup(self):
        project = {"success": True, "isSaved": True}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[ITEMS, KEYS, project])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch(
                {"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
        self.assertEqual(result["error_code"], "BGM_DUCKING_PROJECT_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_malformed_snapshot_guard_response_stops_mutations(self):
        for conflict in (False, [], {"error_code": None}, {"unexpected": True}):
            with (self.subTest(conflict=repr(conflict)),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      ITEMS, KEYS, {"success": True, "isSaved": True, "projectPath": "C:/Projects/episode.ymmp"}])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=BACKUP)) as post,
                  patch.object(server.quality_guard, "verify_snapshot",
                               AsyncMock(return_value=conflict))):
                result = await server.dispatch({
                    "action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False})
            self.assertEqual(result["error_code"], "BGM_DUCKING_SNAPSHOT_UNKNOWN")
            self.assertEqual(result["backup_path"], BACKUP["backup_path"])
            self.assertEqual(result["applied"], [])
            self.assertEqual(post.await_count, 1)

    async def _apply(self, mutation_responses, *, final_readback=None,
                     final_inventory=FINAL_ITEMS, selection=None, project=None):
        if project is None:
            project = {"success": True, "isSaved": True, "projectPath": BACKUP["project_path"]}
        gets = [ITEMS, KEYS, project, KEYS]
        if final_readback is not None:
            gets.append({**final_readback, "ducking_inventory": final_inventory})
        args = {"action": "duck_bgm", "bgm_item_id": "bgm:1", "dry_run": False}
        if selection is not None:
            args["voice_item_ids"] = selection
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
              patch.object(server, "ymm4_post",
                           AsyncMock(side_effect=[BACKUP, *mutation_responses])) as post,
              patch.object(server.quality_guard, "verify_snapshot",
                           AsyncMock(return_value=None))):
            result = await server.dispatch(args)
        return result, post.await_args_list

    async def test_final_volume_receipt_checks_the_original_project_path(self):
        project = {"success": True, "isSaved": True, "projectPath": BACKUP["project_path"],
                   "timeline_id": ITEMS["timeline_id"]}
        for observed, expected in (
            ("C:/PROJECTS/EPISODE.YMMP", None),
            ("C:/Projects/renamed.ymmp", "BGM_DUCKING_VERIFY_FAILED"),
            (None, "BGM_DUCKING_VERIFY_UNKNOWN"),
        ):
            with self.subTest(observed=observed):
                report = readback()
                if observed is not None:
                    report["project_path"] = observed
                result, calls = await self._apply(mutation_receipts(), final_readback=report,
                                                  project=project)
                self.assertEqual(result.get("error_code"), expected)
                self.assertEqual(result.get("verified", False), expected is None)
                self.assertEqual(len(calls), 5)
                if expected:
                    self.assertIs(result["outcome_unknown"], True)
                    self.assertEqual(result["check"], "project")
                    self.assertEqual(result["backup_path"], BACKUP["backup_path"])

    async def test_mutation_echo_for_other_item_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "item_id": "bgm:other"}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(result["backup_path"], BACKUP["backup_path"])
        self.assertEqual(result["applied"], [])
        self.assertEqual(len(calls), 2)

    async def test_mutation_echo_wrong_property_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "prop": "Opacity"}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(len(calls), 2)

    async def test_mutation_echo_wrong_action_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "action": "remove"}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(len(calls), 2)

    async def test_mutation_echo_wrong_frame_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "at": 99}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(len(calls), 2)

    async def test_missing_write_identity_stops_after_last_confirmed_key(self):
        first, second, *_ = mutation_receipts()
        points = ducking.plan(BGM, [VOICE], 100.0)
        for missing_field in ("item_id", "prop", "action", "at"):
            incomplete = second.copy()
            del incomplete[missing_field]
            with self.subTest(missing_field=missing_field):
                result, calls = await self._apply([
                    first, incomplete, {"success": False, "outcome_unknown": True},
                ])
                self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["applied"], points[:1])
                self.assertEqual(result["backup_path"], BACKUP["backup_path"])
                self.assertEqual(len(calls), 3)

    async def test_missing_curve_does_not_authorize_another_write(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        receipts = mutation_receipts()
        first = receipts[0]
        for prior in ([], [first]):
            with self.subTest(prior=len(prior)):
                incomplete = receipts[len(prior)].copy()
                del incomplete["keyframes"]
                result, calls = await self._apply([
                    *prior, incomplete,
                    {"success": False, "outcome_unknown": True},
                ])
                self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["backup_path"], BACKUP["backup_path"])
                self.assertEqual(result["applied"], points[:len(prior)])
                self.assertEqual(len(calls), len(prior) + 2)


    async def test_mutation_echo_wrong_volume_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "keyframes": [
                {"at": 0, "absolute_frame": 0, "value": 100.0},
                {"at": 15, "absolute_frame": 15, "value": 12.0},
            ]}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(result["applied"], [])
        self.assertEqual(len(calls), 2)

    async def test_mutation_echo_duplicate_frame_stops_chain(self):
        result, calls = await self._apply([
            {**mutation_receipts()[0], "keyframes": [
                {"at": 15, "absolute_frame": 15, "value": 100.0},
                {"at": 15, "absolute_frame": 15, "value": 100.0},
            ]}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(len(calls), 2)

    async def test_mutation_echo_checks_previous_and_unplanned_keys_before_next_write(self):
        points = ducking.plan(BGM, [VOICE], 100.0)
        baseline = {"at": 0, "absolute_frame": 0, "value": 100.0}
        first, second = ({**point, "absolute_frame": point["at"]} for point in points[:2])
        first_receipt, second_receipt, *_ = mutation_receipts()
        for keys in (
            [baseline, {**first, "value": 99.0}, second],
            [baseline, second],
            [baseline, first, second, {"at": 33, "absolute_frame": 33, "value": 60.0}],
            [baseline, first, {**second, "absolute_frame": 999}],
            [baseline, first, {**second, "value": float("nan")}],
        ):
            with self.subTest(keys=keys):
                result, calls = await self._apply([
                    first_receipt, {**second_receipt, "keyframes": keys},
                    {"success": False, "outcome_unknown": True},
                ])
                self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
                self.assertEqual(result["applied"], points[:1])
                self.assertEqual(result["backup_path"], BACKUP["backup_path"])
                self.assertEqual(len(calls), 3)

    async def test_revision_cycle_stops_before_third_write(self):
        first, second, *_ = mutation_receipts()
        result, calls = await self._apply([first, {**second, "revision": "r1"}])
        self.assertEqual(result["error_code"], "BGM_DUCKING_OUTCOME_UNKNOWN")
        self.assertEqual(len(result["applied"]), 1)
        self.assertEqual(len(calls), 3)

    async def test_valid_echo_and_unique_revisions_still_verify(self):
        replies = mutation_receipts()
        result, calls = await self._apply(replies, final_readback=readback())
        self.assertTrue(result["success"])
        self.assertTrue(result["verified"])
        self.assertEqual(len(calls), len(replies) + 1)

    async def test_final_check_reads_volume_and_voice_inventory_in_one_host_request(self):
        project = {"success": True, "isSaved": True, "projectPath": BACKUP["project_path"]}
        # The separate inventory request would report the same items and
        # revisions even if a manual Volume edit occurred after the key read.
        gets = [ITEMS, KEYS, project, KEYS,
                {**readback(), "ducking_inventory": FINAL_ITEMS}, FINAL_ITEMS]
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)) as get,
              patch.object(server, "ymm4_post",
                           AsyncMock(side_effect=[BACKUP, *mutation_receipts()])),
              patch.object(server.quality_guard, "verify_snapshot",
                           AsyncMock(return_value=None))):
            result = await server.dispatch({"action": "duck_bgm", "bgm_item_id": "bgm:1",
                                            "dry_run": False})
        self.assertTrue(result["verified"])
        self.assertEqual(get.await_count, 5)
        self.assertEqual(get.await_args.args,
                         ("/items/keyframes?item_id=bgm%3A1&prop=Volume&include_ducking_inventory=1",))

    async def test_separate_inventory_cannot_certify_a_legacy_volume_receipt(self):
        result, _ = await self._apply(mutation_receipts(), final_readback=readback(),
                                      final_inventory=None)
        self.assertEqual(result["error_code"], "BGM_DUCKING_VERIFY_UNKNOWN")
        self.assertEqual(result["check"], "timeline")
        self.assertEqual(len(result["applied"]), 4)
        self.assertEqual(result["backup_path"], BACKUP["backup_path"])
        self.assertNotIn("verified", result)

    async def test_final_inventory_cannot_certify_ducking_after_the_voice_plan_changes(self):
        bgm = FINAL_ITEMS["items"][0]
        new_overlap = {**VOICE, "item_id": "voice:2", "frame": 65}
        for items in ([bgm, {**VOICE, "frame": 21}], [bgm, {**VOICE, "length": 11}],
                      [bgm], [bgm, VOICE, new_overlap], [bgm, VOICE, VOICE],
                      [bgm, VOICE, {**VOICE, "frame": 100}]):
            with self.subTest(items=items):
                result, calls = await self._apply(
                    mutation_receipts(), final_readback=readback(),
                    final_inventory={**FINAL_ITEMS, "items": items})
                self.assertEqual(result.get("error_code"), "BGM_DUCKING_VERIFY_FAILED")
                self.assertEqual(result["check"], "voice_timing")
                self.assertNotIn("verified", result)
                self.assertEqual(len(result["applied"]), 4)
                self.assertEqual(result["backup_path"], BACKUP["backup_path"])
                self.assertEqual(len(calls), 5)

    async def test_final_inventory_verifies_only_the_voices_the_plan_covers(self):
        bgm = FINAL_ITEMS["items"][0]
        for selection, added_frame in ((["voice:1"], 65), (None, 100)):
            with self.subTest(selection=selection, added_frame=added_frame):
                extra = {**VOICE, "item_id": "voice:2", "frame": added_frame}
                result, _ = await self._apply(
                    mutation_receipts(), final_readback=readback(), selection=selection,
                    final_inventory={**FINAL_ITEMS, "items": [extra, VOICE, bgm]})
                self.assertTrue(result["verified"])

    async def test_inconsistent_final_end_frame_preserves_write_receipts_and_backup(self):
        bgm = FINAL_ITEMS["items"][0]
        for items, check in (([{**bgm, "endFrame": 101}, VOICE], "bgm"),
                             ([bgm, {**VOICE, "end_frame": "30"}], "voice_timing")):
            with self.subTest(items=items):
                result, _ = await self._apply(
                    mutation_receipts(), final_readback=readback(),
                    final_inventory={**FINAL_ITEMS, "items": items})
                self.assertEqual(result.get("error_code"), "BGM_DUCKING_VERIFY_FAILED")
                self.assertEqual(result["check"], check)
                self.assertEqual(result["applied"], ducking.plan(BGM, [VOICE], 100.0))
                self.assertEqual(result["backup_path"], BACKUP["backup_path"])
                self.assertNotIn("verified", result)

    async def test_matching_final_end_frames_verify(self):
        bgm = {**FINAL_ITEMS["items"][0], "endFrame": 100}
        voice = {**VOICE, "endFrame": 30, "end_frame": 30}
        result, _ = await self._apply(
            mutation_receipts(), final_readback=readback(),
            final_inventory={**FINAL_ITEMS, "items": [bgm, voice]})
        self.assertTrue(result["verified"])

    async def test_final_inventory_rejects_a_stale_bgm_or_an_unavailable_timeline(self):
        for inventory, code, check in (
                ({**FINAL_ITEMS, "items": [BGM, VOICE]}, "BGM_DUCKING_VERIFY_FAILED", "bgm"),
                ({**FINAL_ITEMS, "timeline_id": "timeline:" + "b" * 32},
                 "BGM_DUCKING_VERIFY_FAILED", "timeline"),
                ({**FINAL_ITEMS, "count": 1}, "BGM_DUCKING_VERIFY_UNKNOWN", "timeline")):
            with self.subTest(inventory=inventory):
                result, calls = await self._apply(
                    mutation_receipts(), final_readback=readback(), final_inventory=inventory)
                self.assertEqual(result.get("error_code"), code)
                self.assertEqual(result["check"], check)
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(len(calls), 5)

    async def test_wrong_item_final_readback_never_certifies_success(self):
        replies = mutation_receipts()
        result, calls = await self._apply(
            replies, final_readback=readback("bgm:other"))
        self.assertEqual(result["error_code"], "BGM_DUCKING_VERIFY_FAILED")
        self.assertNotIn("verified", result)
        self.assertEqual(len(calls), 5)

    async def test_wrong_or_missing_final_timeline_never_certifies_success(self):
        replies = mutation_receipts()
        for timeline_id in ("timeline:" + "b" * 32, None):
            with self.subTest(timeline_id=timeline_id):
                receipt = readback()
                if timeline_id is None:
                    receipt.pop("timeline_id")
                else:
                    receipt["timeline_id"] = timeline_id
                result, calls = await self._apply(replies, final_readback=receipt)
                self.assertEqual(result["error_code"], "BGM_DUCKING_VERIFY_FAILED")
                self.assertTrue(result["outcome_unknown"])
                self.assertNotIn("verified", result)
                self.assertEqual(len(calls), 5)

    async def test_missing_item_final_readback_never_certifies_success(self):
        replies = mutation_receipts()
        result, calls = await self._apply(replies, final_readback=readback(None))
        self.assertEqual(result["error_code"], "BGM_DUCKING_VERIFY_FAILED")
        self.assertEqual(len(calls), 5)


if __name__ == "__main__":
    unittest.main()
