"""Guard script placement against edits between preview and apply."""
import asyncio
import unittest
from unittest.mock import AsyncMock, call, patch

import editplan
import server


class ScriptSnapshotTests(unittest.IsolatedAsyncioTestCase):
    async def test_explicit_start_pins_every_voice_and_rejects_switched_readback(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        adds = [
            {"success": True, "item_id": f"native:{index}", "revision": "r1",
             "frame": 40 + index * 10, "layer": 0, "length": 10}
            for index in range(2)
        ]
        switched = {"items": adds, "count": 2, "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "A"}]}, original, switched,
        ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=adds)) as post:
            result = await server.dispatch({
                "action": "add_script", "start_frame": 40,
                "lines": [{"text": text, "character": "A"} for text in ("one", "two")],
            })
        self.assertEqual(result["error_code"], "SCRIPT_VERIFY_FAILED")
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(result["added"], 2)
        self.assertEqual([entry.args[1]["expected_timeline_id"] for entry in post.await_args_list],
                         [original["timeline_id"]] * 2)

    async def test_explicit_start_rejects_uncertain_inventory_before_first_write(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "A"}]}, {"items": [], "outcome_unknown": True},
        ])), patch.object(server, "ymm4_post", AsyncMock(return_value={"success": False})) as post:
            result = await server.dispatch({
                "action": "add_script", "start_frame": 40,
                "lines": [{"text": "one", "character": "A"}],
            })
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_overlapping_appends_cannot_use_the_same_start_frame(self):
        for cancel_first, response_ready in ((False, False), (True, False), (True, True)):
            with self.subTest(cancel_first=cancel_first, response_ready=response_ready):
                await self._check_overlapping_appends(cancel_first, response_ready)

    async def _check_overlapping_appends(self, cancel_first, response_ready):
        items = []
        synthesis_started = asyncio.Event()
        allow_synthesis = asyncio.Event()
        timeline_id = "timeline:" + "a" * 32

        async def get(path):
            if path == "/characters":
                return {"characters": [{"name": "A"}]}
            self.assertEqual(path, "/items")
            return {"items": list(items), "count": len(items), "timeline_id": timeline_id}

        async def post(path, payload, **_kwargs):
            self.assertEqual(path, "/items/voice")
            text = payload["text"]
            if text == "first":
                synthesis_started.set()
                await allow_synthesis.wait()
            item = {"success": True, **payload, "type": "VoiceItem",
                    "item_id": "native:" + text, "revision": "r1", "length": 10}
            items.append(item)
            return item

        first_lines = [{"character": "A", "text": "first"}]
        if cancel_first:
            first_lines.append({"character": "A", "text": "should not be added"})
        append = {"action": "add_script", "append_after_existing": True}
        second = {**append, "lines": [{"character": "A", "text": "second"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=post)) as host:
            first = asyncio.create_task(server.dispatch({**append, "lines": first_lines}))
            worker = None
            try:
                await asyncio.wait_for(synthesis_started.wait(), timeout=5)
                if cancel_first:
                    worker = server._active_script
                    if response_ready:
                        # Wake the worker before queuing caller cancellation.
                        allow_synthesis.set()
                    first.cancel()
                    with self.assertRaises(asyncio.CancelledError):
                        await first
                dry_run = await server.dispatch({**second, "dry_run": True})
                self.assertTrue(dry_run["success"])
                if not response_ready:
                    overlap = await asyncio.wait_for(server.dispatch(second), timeout=5)
                    self.assertEqual(overlap.get("error_code"), "SCRIPT_IN_PROGRESS")
                    self.assertEqual(overlap["added"], 0)
                host.assert_awaited_once()
            finally:
                allow_synthesis.set()
                if not first.cancelled():
                    completed = await asyncio.wait_for(first, timeout=5)
                elif worker is not None:
                    completed = await asyncio.wait_for(worker, timeout=5)
            if cancel_first:
                self.assertEqual(completed["error_code"], "SCRIPT_CANCELLED")
                self.assertEqual(completed["added"], 1)
            else:
                self.assertTrue(completed["verified"])

            retried = await server.dispatch(second)
            self.assertTrue(retried["verified"])
            self.assertEqual([(item["text"], item["frame"]) for item in items],
                             [("first", 0), ("second", 10)])

    async def test_append_preview_hash_cannot_be_used_on_a_different_empty_timeline(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        switched = {**original, "timeline_id": "timeline:" + "b" * 32}
        args = {"action": "add_script", "append_after_existing": True,
                "lines": [{"text": "hello", "character": "A"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[original, switched])) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            preview = await server.dispatch({**args, "dry_run": True})
            self.assertNotEqual(preview["snapshot_hash"], editplan.snapshot_hash([]))
            result = await server.dispatch({**args, "expected_snapshot_hash": preview["snapshot_hash"]})
        self.assertEqual(result["error_code"], "SNAPSHOT_CONFLICT")
        self.assertEqual(get.await_args_list, [call("/items"), call("/items")])
        post.assert_not_awaited()

    async def test_preview_upgrades_legacy_hash_and_the_reviewed_timeline_can_apply(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        args = {"action": "add_script", "lines": [{"text": "hello", "character": "A"}]}
        legacy = editplan.snapshot_hash([])
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                original, original, {"characters": [{"name": "A"}]}, original,
                {**original, "count": 1, "items": [{**added, "type": "VoiceItem", "text": "hello"}]},
        ])), patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post:
            preview = await server.dispatch({**args, "dry_run": True, "expected_snapshot_hash": legacy})
            self.assertNotEqual(preview["snapshot_hash"], legacy)
            result = await server.dispatch({**args, "expected_snapshot_hash": preview["snapshot_hash"]})
        self.assertTrue(result["verified"])
        post.assert_awaited_once()
        self.assertEqual(post.await_args.args[1]["expected_timeline_id"], original["timeline_id"])

    async def test_reviewed_script_stops_when_the_live_timeline_changes_during_preflight(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        changed = {**original, "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                original, {"characters": [{"name": "A"}]}, changed,
        ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({
                "action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "expected_snapshot_hash": editplan.snapshot_hash([]),
            })
        self.assertEqual(result["error_code"], "TIMELINE_CHANGED")
        post.assert_not_awaited()

    async def test_append_pins_each_voice_write_when_the_host_reports_a_timeline(self):
        timeline_id = "timeline:" + "a" * 32
        snapshot = {"items": [], "count": 0, "timeline_id": timeline_id}
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        conflict = {"success": False, "error_code": "TIMELINE_CHANGED", "outcome_unknown": True}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "A"}]}, snapshot,
        ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[added, conflict])) as post:
            result = await server.dispatch({
                "action": "add_script", "append_after_existing": True,
                "lines": [{"text": text, "character": "A"} for text in ("one", "two", "three")],
            })
        self.assertEqual(result["failure"], conflict)
        self.assertEqual(result["details"], [added])
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual([entry.args[1]["expected_timeline_id"] for entry in post.await_args_list],
                         [timeline_id, timeline_id])

    async def test_append_readback_checks_for_overlaps_with_other_items(self):
        timeline_id = "timeline:" + "a" * 32
        existing = {"item_id": "native:existing", "revision": "before",
                    "frame": 0, "layer": 0, "length": 20}
        original = {"items": [existing], "count": 1, "timeline_id": timeline_id}
        receipt = {"success": True, "item_id": "native:voice", "revision": "r1",
                   "frame": 20, "layer": 0, "length": 10}
        voice = {**receipt, "type": "VoiceItem", "text": "hello"}
        for changes, expected_failure in (
                ({"frame": 1, "revision": "moved"}, "APPEND_OVERLAP"),
                ({"frame": 25, "revision": "moved"}, "APPEND_OVERLAP"),
                ({"frame": 25, "layer": 1}, None),
                ({"frame": 30, "revision": "moved"}, "APPEND_ORDER_CHANGED"),
                ({}, None),
                ({"length": None}, "APPEND_TIMING_UNAVAILABLE")):
            readback = {"items": [voice, {**existing, **changes}],
                        "count": 2, "timeline_id": timeline_id}
            with (self.subTest(changes=changes),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": [{"name": "A"}]}, original, readback])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post):
                result = await server.dispatch({
                    "action": "add_script", "append_after_existing": True,
                    "lines": [{"text": "hello", "character": "A"}],
                })
                post.assert_awaited_once()
                if expected_failure is None:
                    self.assertTrue(result["verified"], result)
                else:
                    self.assertEqual(result["error_code"], "SCRIPT_VERIFY_FAILED")
                    self.assertEqual(result["verification_failures"][0]["reason"], expected_failure)
                    self.assertEqual(result["verification_failures"][0]["item_id"], "native:existing")
                    self.assertEqual(result["details"], [receipt])
                    self.assertNotIn("verified", result)

    async def test_append_readback_preserves_gap_for_preexisting_items(self):
        existing = {"item_id": "native:existing", "revision": "r0", "frame": 0,
                    "layer": 1, "length": 20}
        receipt = {"success": True, "item_id": "native:voice", "revision": "r1",
                   "frame": 25, "layer": 0, "length": 5}
        second = {**receipt, "item_id": "native:second", "layer": 1, "frame": 35}
        voices = [{**receipt, "type": "VoiceItem", "text": "hello"},
                  {**second, "type": "VoiceItem", "text": "world"}]
        for other, should_pass in (
            (existing, True),
            ({**existing, "length": 22}, False),
            ({**existing, "item_id": "native:concurrent", "frame": 40}, True),
        ):
            with (self.subTest(other=other),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": [{"name": "A"}]}, {"items": [existing]},
                      {"items": [*voices, other]},
                  ])), patch.object(server, "ymm4_post", AsyncMock(side_effect=[receipt, second])) as post):
                result = await server.dispatch({
                    "action": "add_script", "append_after_existing": True, "gap": 5,
                    "lines": [{"text": "hello", "character": "A", "layer": 0},
                              {"text": "world", "character": "A", "layer": 1}],
                })
                self.assertEqual(post.await_count, 2)
                if should_pass:
                    self.assertTrue(result["verified"], result)
                else:
                    self.assertEqual(result.get("error_code"), "SCRIPT_VERIFY_FAILED", result)
                    self.assertEqual(result["verification_failures"][0]["reason"], "APPEND_ORDER_CHANGED")
                    self.assertEqual(result["details"], [receipt, second])

    async def test_append_rejects_readback_from_a_different_timeline_even_with_the_same_item(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        readback = {"items": [added], "count": 1, "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "A"}]}, original, readback,
        ])), patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post:
            result = await server.dispatch({
                "action": "add_script", "append_after_existing": True,
                "lines": [{"text": "hello", "character": "A"}],
            })
        self.assertEqual(result["error_code"], "SCRIPT_VERIFY_FAILED")
        self.assertTrue(result["outcome_unknown"])
        post.assert_awaited_once()

    async def test_write_is_not_verified_by_an_indeterminate_timeline_readback(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        for flag in (True, None, 0):
            readback = {**original, "success": True, "items": [added], "count": 1,
                        "outcome_unknown": flag}
            with (self.subTest(flag=flag), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    {"characters": [{"name": "A"}]}, original, readback,
            ])), patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post):
                result = await server.dispatch({
                    "action": "add_script", "append_after_existing": True,
                    "lines": [{"text": "hello", "character": "A"}],
                })
            self.assertEqual(result.get("error_code"), "SCRIPT_VERIFY_FAILED")
            self.assertIs(result["outcome_unknown"], True)
            self.assertEqual(result["added"], 1)
            self.assertNotIn("verified", result)
            post.assert_awaited_once()

    async def test_script_rejects_indeterminate_character_inventory_before_any_write(self):
        for marker in ({"outcome_unknown": True}, {"outcome_unknown": 0},
                       {"error_code": "CHARACTERS_UNAVAILABLE"}, {"success": 1},
                       {"characters": None}, {"characters": [{"name": "A"}, {}]}):
            with (self.subTest(marker=marker),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"success": True, "characters": [{"name": "A"}], **marker},
                      {"items": [], "count": 0},
                  ])) as get,
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({
                    "action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                })
                self.assertEqual(result.get("error_code"), "CHARACTERS_UNAVAILABLE", result)
                get.assert_awaited_once_with("/characters")
                post.assert_not_awaited()

    async def test_indeterminate_project_fps_cannot_authorize_script_synthesis(self):
        project = {"success": True, "fps": 30}
        for marker in ({"outcome_unknown": True}, {"outcome_unknown": 0}, {"error_code": "UNAVAILABLE"}):
            with (self.subTest(marker=marker),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {**project, **marker}, {"characters": [{"name": "A"}]}, {"items": []},
                  ])) as get,
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({
                    "action": "add_script", "use_project_fps": True,
                    "lines": [{"text": "hello", "character": "A"}],
                })
            self.assertEqual(result.get("error_code"), "PROJECT_FPS_UNAVAILABLE")
            get.assert_awaited_once_with("/project")
            post.assert_not_awaited()

    async def test_project_fps_and_script_inventory_must_describe_the_same_timeline(self):
        timeline = "timeline:" + "a" * 32
        for dry_run in (True, False):
            for marker, error in (
                ({"timeline_id": "timeline:" + "b" * 32}, "TIMELINE_CHANGED"),
                ({}, "TIMELINE_ID_UNAVAILABLE"),
            ):
                responses = [{"success": True, "fps": 60, "timeline_id": timeline}]
                if not dry_run:
                    responses.append({"characters": [{"name": "A"}]})
                responses.append({"items": [], "count": 0, **marker})
                with (self.subTest(dry_run=dry_run, marker=marker),
                      patch.object(server, "ymm4_get", AsyncMock(side_effect=responses)),
                      patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                    result = await server.dispatch({
                        "action": "add_script", "use_project_fps": True,
                        "append_after_existing": dry_run, "dry_run": dry_run,
                        "lines": [{"text": "hello", "character": "A"}],
                    })
                self.assertEqual(result.get("error_code"), error, result)
                self.assertEqual(result["added"], 0)
                self.assertNotIn("snapshot_hash", result)
                post.assert_not_awaited()

    async def test_project_fps_for_a_different_reviewed_timeline_stops_before_character_lookup(self):
        initial = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        switched = {"success": True, "fps": 60, "timeline_id": "timeline:" + "b" * 32}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  initial, switched, {"characters": [{"name": "A"}]}, initial,
              ])) as get,
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "add_script", "use_project_fps": True,
                "expected_snapshot_hash": editplan.snapshot_hash([]),
                "lines": [{"text": "hello", "character": "A"}],
            })
        self.assertEqual(result.get("error_code"), "TIMELINE_CHANGED", result)
        self.assertEqual(get.await_args_list, [call("/items"), call("/project")])
        post.assert_not_awaited()

    async def test_invalid_project_timeline_cannot_certify_fps(self):
        for identity in (None, "invalid", 1):
            with (self.subTest(identity=identity),
                  patch.object(server, "ymm4_get", AsyncMock(return_value={
                      "success": True, "fps": 60, "timeline_id": identity,
                  })) as get,
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({
                    "action": "add_script", "use_project_fps": True, "dry_run": True,
                    "lines": [{"text": "hello", "character": "A"}],
                })
            self.assertEqual(result.get("error_code"), "TIMELINE_ID_UNAVAILABLE", result)
            get.assert_awaited_once_with("/project")
            post.assert_not_awaited()

    async def test_append_preview_uses_fps_from_matching_timeline(self):
        timeline = "timeline:" + "a" * 32
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  {"success": True, "fps": 60, "timeline_id": timeline},
                  {"items": [], "count": 0, "timeline_id": timeline},
              ])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "add_script", "use_project_fps": True,
                "append_after_existing": True, "dry_run": True,
                "lines": [{"text": "hello", "character": "A"}],
            })
        self.assertTrue(result["success"], result)
        self.assertEqual(result["fps_used"], 60)
        self.assertIn("snapshot_hash", result)
        post.assert_not_awaited()

    async def test_append_verifies_readback_on_the_pinned_timeline(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        readback = {**original, "items": [{**added, "type": "VoiceItem", "text": "hello"}], "count": 1}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "A"}]}, original, readback,
        ])), patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post:
            result = await server.dispatch({
                "action": "add_script", "append_after_existing": True,
                "lines": [{"text": "hello", "character": "A"}],
            })
        self.assertTrue(result["verified"])
        post.assert_awaited_once()
        self.assertEqual(post.await_args.args[1]["expected_timeline_id"], original["timeline_id"])

    async def test_script_checks_voice_type_and_requested_dialogue_after_write(self):
        original = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        line = "こんにちは\n次の行"
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 10}
        for metadata, mismatches in (
                ({"type": "YukkuriMovieMaker.Project.Items.VoiceItem",
                  "text": "こんにちは\r\n次の行"}, []),
                ({"type": "TextItem", "text": line}, ["type"]),
                ({"type": "FakeVoiceItem", "text": line}, ["type"]),
                ({"type": "VoiceItem", "text": "別のセリフ"}, ["text"]),
                ({"type": "VoiceItem", "text": line + " "}, ["text"]),
                ({"type": "VoiceItem", "text": line, "character": "A"}, []),
                ({"type": "VoiceItem", "text": line, "character": "B"}, ["character"]),
                ({"type": "VoiceItem", "text": line, "character": None}, ["character"]),
                ({}, ["type", "text"])):
            readback = {**original, "count": 1, "items": [{**added, **metadata}]}
            with (self.subTest(metadata=metadata),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": [{"name": "A"}]}, original, readback])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post):
                result = await server.dispatch({"action": "add_script", "lines": [
                    {"text": line, "character": "A"}]})
                post.assert_awaited_once()
                if mismatches:
                    self.assertEqual(result["error_code"], "SCRIPT_VERIFY_FAILED")
                    self.assertEqual(result["verification_failures"][0]["fields"], mismatches)
                    self.assertTrue(result["outcome_unknown"])
                    self.assertEqual(result["added"], 1)
                else:
                    self.assertTrue(result["verified"])

    async def test_wrong_voice_content_stops_before_sending_next_line(self):
        first = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 4, "layer": 0, "length": 10}
        following = {**first, "item_id": "native:two", "revision": "r2",
                     "frame": 14, "type": "VoiceItem", "text": "two"}
        request = {"action": "add_script", "start_frame": 4, "lines": [
            {"text": "one\nline", "character": "A"}, {"text": "two", "character": "A"}]}
        for native, fields in (
                ({"type": "TextItem", "text": "one\nline"}, ["type"]),
                ({"type": "VoiceItem", "text": "different"}, ["text"]),
                ({"type": "VoiceItem", "text": "", "character": "B"}, ["text", "character"]),
                ({"type": "VoiceItem", "text": "one\r\nline", "character": "A"}, [])):
            readback = {"items": [{**first, "type": "VoiceItem", "text": "one\nline"}, following]}
            with (
                self.subTest(native=native),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    {"characters": [{"name": "A"}]}, {"items": []}, readback])) as get,
                patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                    {**first, **native}, following])) as post,
            ):
                result = await server.dispatch(request)
                if fields:
                    self.assertEqual(result.get("error_code"), "VOICE_CONTENT_UNVERIFIED", result)
                    self.assertEqual(result["content"]["fields"], fields)
                    self.assertEqual((result["added"], result["failed_line"]), (1, 0))
                    self.assertTrue(result["outcome_unknown"])
                    post.assert_awaited_once()
                    self.assertEqual(get.await_count, 2)
                else:
                    self.assertTrue(result["verified"], result)
                    self.assertEqual(post.await_count, 2)

    async def test_conflicting_voice_end_frame_stops_before_sending_next_line(self):
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 40, "layer": 0, "length": 10}
        for end in (49, 50.0, True):
            with (self.subTest(end=end),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": [{"name": "A"}]}, {"items": [], "count": 0}])),
                  patch.object(server, "ymm4_post", AsyncMock(
                      return_value={**added, "endFrame": end})) as post):
                result = await server.dispatch({"action": "add_script", "start_frame": 40, "lines": [
                    {"text": text, "character": "A"} for text in ("one", "two")]})
                self.assertEqual(result.get("error_code"), "VOICE_LENGTH_UNKNOWN", result)
                self.assertTrue(result["outcome_unknown"])
                post.assert_awaited_once()

    async def test_conflicting_final_voice_end_frame_cannot_verify_script(self):
        added = {"success": True, "item_id": "native:one", "revision": "r1",
                 "frame": 40, "layer": 0, "length": 10, "endFrame": 50}
        for end, verified in ((50, True), (51, False), (50.0, False)):
            observed = {**added, "endFrame": end, "type": "VoiceItem", "text": "one"}
            with (self.subTest(end=end),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": [{"name": "A"}]}, {"items": [], "count": 0},
                      {"items": [observed], "count": 1}])),
                  patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post):
                result = await server.dispatch({"action": "add_script", "start_frame": 40,
                                                "lines": [{"text": "one", "character": "A"}]})
                self.assertEqual(result.get("verified", False), verified, result)
                if not verified:
                    self.assertEqual(result["error_code"], "SCRIPT_VERIFY_FAILED")
                    self.assertEqual(result["verification_failures"][0]["fields"], ["endFrame"])
                post.assert_awaited_once()

    async def test_append_stops_on_a_reused_item_id_or_unverified_receipt(self):
        prior = {"item_id": "native:one", "revision": "r1", "frame": 0, "layer": 0, "length": 10}
        for receipt in (
            {**prior, "frame": 10, "success": True},
            {**prior, "item_id": "native:new", "frame": 10, "success": True, "outcome_unknown": True},
            {**prior, "item_id": "native:new", "frame": 10, "success": True, "verified": False},
        ):
            with self.subTest(receipt=receipt), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    {"characters": [{"name": "A"}]}, {"items": [prior], "count": 1},
                    {"items": [receipt], "count": 1},
            ])), patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post:
                result = await server.dispatch({
                    "action": "add_script", "append_after_existing": True,
                    "lines": [{"text": text, "character": "A"} for text in ("one", "two")],
                })
            self.assertFalse(result["success"])
            self.assertTrue(result["outcome_unknown"])
            self.assertEqual(result["added"], 0)
            post.assert_awaited_once()

    async def test_change_during_character_preflight_stops_before_first_write(self):
        empty_hash = editplan.snapshot_hash([])
        args = {"action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "expected_snapshot_hash": empty_hash}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"success": True, "items": []},
                {"success": True, "characters": [{"name": "A"}]},
                {"success": True, "items": [{"item_id": "other", "frame": 0, "length": 10}]}])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(args)
        self.assertEqual(result["error_code"], "SNAPSHOT_CONFLICT")
        self.assertEqual(result["added"], 0)
        post.assert_not_awaited()

    async def test_conflict_stops_before_voice_synthesis(self):
        args = {"action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "expected_snapshot_hash": editplan.snapshot_hash([])}
        changed = {"success": True, "items": [{"item_id": "x", "frame": 0, "layer": 0, "length": 10}]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=changed)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(args)
        self.assertEqual(result["error_code"], "SNAPSHOT_CONFLICT")
        post.assert_not_awaited()

    async def test_dry_run_returns_observed_hash(self):
        args = {"action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "expected_snapshot_hash": editplan.snapshot_hash([]), "dry_run": True}
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "items": []})), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(args)
        self.assertEqual(result["snapshot_hash"], args["expected_snapshot_hash"])
        post.assert_not_awaited()

    async def test_append_rejects_unreliable_inventory_in_preview_and_apply(self):
        for dry_run in (True, False):
            for inventory, code in (
                ({"items": [], "count": 1}, "ITEMS_INVENTORY_INCOMPLETE"),
                ({"items": [], "error_code": "ITEMS_UNAVAILABLE"}, "ITEMS_UNAVAILABLE"),
                ({"items": [], "count": 0, "outcome_unknown": True}, "ITEMS_UNAVAILABLE"),
                ({"items": [{"layer": "0", "frame": 10, "length": 20}]}, "ITEMS_UNAVAILABLE"),
            ):
                with self.subTest(dry_run=dry_run, inventory=inventory):
                    responses = [inventory] if dry_run else [{"characters": [{"name": "A"}]}, inventory]
                    with patch.object(server, "ymm4_get", AsyncMock(side_effect=responses)), \
                         patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                        result = await server.dispatch({
                            "action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                            "append_after_existing": True, "dry_run": dry_run,
                        })
                    self.assertFalse(result["success"])
                    self.assertEqual(result["error_code"], code)
                    post.assert_not_awaited()

    async def test_guarded_append_uses_the_verified_inventory_for_placement(self):
        existing = {"item_id": "native:existing", "revision": "r1", "frame": 10, "layer": 0,
                    "length": 20, "endFrame": 30}
        snapshot = {"items": [existing], "count": 1}
        added = {"success": True, "item_id": "native:new", "revision": "r2",
                 "frame": 35, "layer": 0, "length": 15}
        responses = [snapshot, {"characters": [{"name": "A"}]}, snapshot,
                     {"items": [existing, {**added, "type": "VoiceItem", "text": "hello"}], "count": 2}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=responses)) as get, \
             patch.object(server, "ymm4_post", AsyncMock(return_value=added)) as post:
            result = await server.dispatch({
                "action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "append_after_existing": True, "gap": 5,
                "expected_snapshot_hash": editplan.snapshot_hash([existing]),
            })
        self.assertTrue(result["success"])
        self.assertEqual(result["start_frame_used"], 35)
        self.assertEqual(post.await_args.args[1]["frame"], 35)
        self.assertEqual(get.await_args_list, [call("/items"), call("/characters"), call("/items"), call("/items")])

    async def test_append_rejects_conflicting_or_noninteger_end_before_preview_or_write(self):
        existing = {"item_id": "native:existing", "revision": "r1",
                    "frame": 0, "layer": 0, "length": 10, "endFrame": 10}
        timeline_id = "timeline:" + "1" * 32
        for reported_end in (100, 10.0, None):
            for dry_run in (True, False):
                for guarded in (True, False):
                    with self.subTest(end=reported_end, dry_run=dry_run, guarded=guarded):
                        bad_item = {**existing, "endFrame": reported_end}
                        bad = {"items": [bad_item], "count": 1, "timeline_id": timeline_id}
                        good = {**bad, "items": [existing]}
                        responses = [good] if guarded else []
                        if not dry_run:
                            responses.append({"characters": [{"name": "A"}]})
                        responses.extend([bad, bad])
                        args = {"action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                                "append_after_existing": True, "dry_run": dry_run}
                        if guarded:
                            args["expected_snapshot_hash"] = editplan.snapshot_hash([existing])
                        receipt = {"success": False}
                        with patch.object(server, "ymm4_get", AsyncMock(side_effect=responses)), \
                             patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post:
                            result = await server.dispatch(args)
                        self.assertFalse(result["success"])
                        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
                        self.assertIn("endFrame", result["error"])
                        self.assertNotIn("snapshot_hash", result)
                        post.assert_not_awaited()

    async def test_guarded_append_preview_does_not_attest_to_a_changed_inventory(self):
        changed = {"items": [{"item_id": "native:other", "frame": 10, "layer": 0, "length": 20}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[{"items": []}, changed])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({
                "action": "add_script", "lines": [{"text": "hello", "character": "A"}],
                "append_after_existing": True, "dry_run": True,
                "expected_snapshot_hash": editplan.snapshot_hash([]),
            })
        self.assertEqual(result["error_code"], "SNAPSHOT_CONFLICT")
        self.assertNotIn("snapshot_hash", result)
        post.assert_not_awaited()
