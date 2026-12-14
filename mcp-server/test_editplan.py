"""Declarative EditPlan validation, diff, idempotency, and MCP dispatch. No YMM4 required."""
import asyncio
import unittest
from unittest.mock import AsyncMock, call, patch

import httpx
import editplan
import server


ROLLBACK_TIMELINE_ID = "timeline:" + "a" * 32


def sample_plan(**overrides):
    plan = {
        "project": {"fps": 30},
        "gap": 0,
        "scenes": [
            {
                "id": "intro",
                "items": [
                    {"id": "bg-1", "type": "video", "source": "C:/Videos/play.mp4", "layer": 0, "frame": 0},
                    {"id": "line-1", "type": "dialogue", "character": "ゆっくり霊夢", "text": "こんにちは", "layer": 7},
                    {"id": "cap-1", "type": "subtitle", "text": "こんにちは", "layer": 9, "length": 90},
                ],
            }
        ],
    }
    plan.update(overrides)
    return {"plan": plan, "idempotency_key": "episode-1"}


def one_text_plan(text="hello"):
    return {"plan": {"scenes": [{"id": "scene", "items": [
        {"id": "caption", "type": "text", "text": text, "frame": 0, "layer": 1, "length": 10}
    ]}]}, "idempotency_key": "edit-1"}


def one_text_record(revision="r1"):
    return {"idempotency_key": "edit-1", "plan_hash": editplan.plan_hash(
        editplan.parse_plan(one_text_plan())), "items": [
            {"id": "caption", "item_id": "native:caption", "revision": revision}]}


def one_video_plan():
    return {"plan": {"scenes": [{"id": "scene", "items": [
        {"id": "clip", "type": "video", "source": "C:/Videos/play.mp4",
         "frame": 0, "layer": 1, "length": 10}
    ]}]}}


def one_voice_plan(**fields):
    return {"plan": {"scenes": [{"id": "scene", "items": [
        {"id": "line", "type": "dialogue", "character": "ゆっくり霊夢",
         "text": "こんにちは", "layer": 7, **fields}
    ]}]}}


def voice_item(**fields):
    return {"item_id": "native:existing-line", "revision": "r1", "type": "VoiceItem",
            "frame": 0, "length": 80, "layer": 7, "text": "こんにちは", **fields}


def video_item(item_id="native:clip", **fields):
    return {"item_id": item_id, "revision": "r1", "type": "VideoItem", "frame": 0,
            "length": 10, "layer": 1, "source_path": r"c:\VIDEOS\PLAY.MP4",
            "text": "Visible clip name", **fields}


class ParsePlanTests(unittest.TestCase):
    def test_explicit_frames_cannot_escape_their_scene(self):
        text_item = {"id": "b", "type": "text", "text": "b", "layer": 1, "length": 10}
        first = {"id": "a", "duration_policy": "explicit", "duration": 30,
                 "items": [{**text_item, "id": "a"}]}
        for second in ({"id": "b", "items": [{**text_item, "frame": 5}]},
                       {"id": "b", "duration_policy": "explicit", "duration": 10,
                        "items": [{**text_item, "frame": 35}]}):
            with self.subTest(second=second), self.assertRaises(ValueError):
                editplan.parse_plan({"plan": {"scenes": [first, second]}})
        with self.assertRaises(ValueError):
            editplan.parse_plan({"plan": {"start_frame": 2147483640, "scenes": [
                {"id": "a", "duration_policy": "explicit", "duration": 20,
                 "items": [{**text_item, "length": 1}]}]}})

    def test_snapshot_hash_ignores_item_order_but_detects_revision_changes(self):
        items = [{"item_id": "a", "revision": "r1", "frame": 0},
                 {"item_id": "b", "revision": "r1", "frame": 10}]
        self.assertEqual(editplan.snapshot_hash(items), editplan.snapshot_hash(list(reversed(items))))
        self.assertNotEqual(editplan.snapshot_hash(items),
                            editplan.snapshot_hash([{**items[0], "revision": "r2"}, items[1]]))

    def test_snapshot_hash_uses_the_same_legacy_media_source_as_reconciliation(self):
        current = video_item()
        source = current["source_path"]
        without_source = {key: value for key, value in current.items() if key != "source_path"}
        for alias in ("path", "source"):
            with self.subTest(alias=alias):
                same = {**without_source, alias: source}
                changed = {**same, alias: "C:/Videos/different.mp4"}
                self.assertEqual(editplan.current_fingerprint(current), editplan.current_fingerprint(same))
                self.assertEqual(editplan.snapshot_hash([current]), editplan.snapshot_hash([same]))
                self.assertNotEqual(editplan.snapshot_hash([same]), editplan.snapshot_hash([changed]))
        self.assertEqual(editplan.snapshot_hash([current]), editplan.snapshot_hash([
            {**current, "path": "C:/Videos/ignored.mp4", "source": "C:/Videos/ignored.mp4"}]))

    def test_assigns_sequential_frames_and_hashes_stably(self):
        parsed = editplan.parse_plan(sample_plan())
        items = editplan.flatten_items(parsed)
        self.assertEqual(items[0]["frame"], 0)
        self.assertEqual(items[0]["kind"], "video")
        self.assertEqual(items[1]["frame_source"], "sequential")
        self.assertGreater(items[1]["length"], 1)
        self.assertEqual(items[2]["kind"], "text")
        self.assertEqual(editplan.plan_hash(parsed), editplan.plan_hash(editplan.parse_plan(sample_plan())))

    def test_rejects_invalid_plans_before_any_diff(self):
        invalid = [
            {},
            {"plan": {"scenes": []}},
            {"plan": {"scenes": [{"id": "a", "items": [{"id": "x", "type": "laser"}]}]}},
            {"plan": {"scenes": [{"id": "a", "items": [{"id": "x", "type": "video", "source": "rel.mp4"}]}]}},
            {"plan": {"scenes": [{"id": "a", "items": [
                {"id": "x", "type": "image", "source": "C:/a.png", "layer": 0}]}]}},
            {"plan": {"scenes": [{"id": "a", "items": [
                {"id": "x", "type": "dialogue", "character": "A", "text": "hi", "extra": 1}]}]}},
            {"plan": {"scenes": [{"id": "a", "items": [
                {"id": "dup", "type": "text", "text": "a", "length": 1},
                {"id": "dup", "type": "text", "text": "b", "length": 1}]}]}},
            {"plan": {"scenes": [{"id": "a", "duration_policy": "explicit", "items": [
                {"id": "x", "type": "text", "text": "a", "length": 1}]}]}},
            {"idempotency_key": " padded", "plan": {"scenes": [{"id": "a", "items": [
                {"id": "x", "type": "text", "text": "a", "length": 1}]}]}},
            {"atomic_scenes": "true", "plan": {"scenes": [{"id": "a", "items": [
                {"id": "x", "type": "text", "text": "a", "length": 1}]}]}},
        ]
        for args in invalid:
            with self.subTest(args=args), self.assertRaises(ValueError):
                editplan.parse_plan(args)

    def test_atomic_scenes_defaults_true_and_changes_plan_hash(self):
        parsed = editplan.parse_plan(sample_plan())
        self.assertTrue(parsed["atomic_scenes"])
        off = editplan.parse_plan({**sample_plan(), "atomic_scenes": False})
        self.assertFalse(off["atomic_scenes"])
        self.assertNotEqual(editplan.plan_hash(parsed), editplan.plan_hash(off))
        enabled = editplan.parse_plan({**sample_plan(), "atomic_scenes": True})
        self.assertEqual(editplan.plan_hash(parsed), editplan.plan_hash(enabled))

    def test_checkpoint_reason_validation(self):
        self.assertTrue(editplan.checkpoint_id_ok("cp_" + "a" * 32))
        self.assertFalse(editplan.checkpoint_id_ok("cp_ab"))
        self.assertFalse(editplan.checkpoint_id_ok("../cp_x"))
        self.assertEqual(editplan.parse_reason({"reason": "before apply"}), "before apply")
        with self.assertRaises(ValueError):
            editplan.parse_reason({"reason": "x" * 201})

    def test_checkpoint_id_requires_exact_ascii_token(self):
        for token in ("cp_" + "a" * 8, "cp_" + "Z9" * 32):
            with self.subTest(token=token):
                self.assertTrue(editplan.checkpoint_id_ok(token))
        for token in (
            "cp_" + "a" * 7,
            "cp_" + "a" * 65,
            "cp_" + "a" * 8 + "\n",
            "cp_" + "a" * 8 + "\r\n",
            "cp_" + "a" * 8 + "\t",
            "cp_" + "a" * 8 + "/",
            "cp_" + "a" * 7 + "é",
            None,
            123,
        ):
            with self.subTest(token=token):
                self.assertFalse(editplan.checkpoint_id_ok(token))

    def test_group_ops_keeps_scene_order(self):
        ops = [
            {"id": "a", "scene_id": "intro", "op": "add"},
            {"id": "b", "scene_id": "intro", "op": "keep"},
            {"id": "c", "scene_id": "body", "op": "add"},
        ]
        grouped = editplan.group_ops_by_scene(ops)
        self.assertEqual([g["id"] for g in grouped], ["intro", "body"])
        self.assertEqual([op["id"] for op in grouped[0]["ops"]], ["a", "b"])

    def test_explicit_scene_duration_and_unique_scene_ids(self):
        parsed = editplan.parse_plan({"plan": {"scenes": [
            {"id": "a", "duration_policy": "explicit", "duration": 300, "items": [
                {"id": "t1", "type": "text", "text": "a", "length": 30, "layer": 1}]},
            {"id": "b", "items": [
                {"id": "t2", "type": "text", "text": "b", "length": 10, "layer": 1}]},
        ]}})
        self.assertEqual(parsed["scenes"][1]["start_frame"], 300)
        with self.assertRaises(ValueError):
            editplan.parse_plan({"plan": {"scenes": [
                {"id": "a", "items": [{"id": "t1", "type": "text", "text": "a", "length": 1}]},
                {"id": "a", "items": [{"id": "t2", "type": "text", "text": "b", "length": 1}]},
            ]}})


class DiffAndReplayTests(unittest.TestCase):
    def test_empty_timeline_plans_adds_and_content_match_keeps(self):
        parsed = editplan.parse_plan(sample_plan())
        preview = editplan.diff_plan(parsed, [], None, ["ゆっくり霊夢"])
        self.assertTrue(preview["dry_run"])
        self.assertEqual(preview["added"], 3)
        self.assertEqual(preview["kept"], 0)
        self.assertEqual([op["kind"] for op in preview["ops"]], ["video", "voice", "text"])
        self.assertEqual(preview["ops"][1]["payload"]["character"], "ゆっくり霊夢")
        self.assertNotIn("length", preview["ops"][1]["payload"])

        current = [
            {"item_id": "native:bg", "type": "VideoItem", "layer": 0, "frame": 0, "length": 900,
             "text": "C:/Videos/play.mp4", "revision": "r0"},
            {"item_id": "native:line", "type": "VoiceItem", "layer": 7, "frame": 0, "length": 80,
             "text": "こんにちは", "character": "ゆっくり霊夢", "revision": "r1"},
        ]
        matched = editplan.diff_plan(parsed, current, None, ["ゆっくり霊夢"])
        self.assertEqual(matched["kept"], 2)
        self.assertEqual(matched["added"], 1)
        self.assertEqual(matched["ops"][2]["id"], "cap-1")

    def test_existing_voice_without_character_is_an_explicit_conflict(self):
        plan = editplan.parse_plan(one_voice_plan(frame=0))
        for item in (voice_item(), voice_item(character=""), voice_item(character=None)):
            with self.subTest(item=item):
                preview = editplan.diff_plan(plan, [item])
                self.assertFalse(preview["passed"])
                self.assertEqual(preview["added"], 0)
                self.assertEqual(preview["warnings"][0]["reason"], "VOICE_CHARACTER_UNAVAILABLE")

    def test_explicitly_repeated_voice_is_allowed_at_a_different_frame(self):
        preview = editplan.diff_plan(editplan.parse_plan(one_voice_plan(frame=100)), [voice_item()])
        self.assertTrue(preview["passed"])
        self.assertEqual(preview["added"], 1)

    def test_known_voice_character_is_checked_in_the_snapshot_hash(self):
        item = voice_item(character="ゆっくり霊夢")
        self.assertNotEqual(
            editplan.snapshot_hash([item]),
            editplan.snapshot_hash([{**item, "character": "ゆっくり魔理沙"}]))

    def test_bindings_and_idempotent_replay(self):
        parsed = editplan.parse_plan(sample_plan())
        record = {
            "idempotency_key": "episode-1",
            "plan_hash": editplan.plan_hash(parsed),
            "items": [
                {"id": "bg-1", "item_id": "native:bg", "revision": "r0"},
                {"id": "line-1", "item_id": "native:line", "revision": "r1"},
                {"id": "cap-1", "item_id": "native:cap", "revision": "r2"},
            ],
        }
        current = [
            {"item_id": "native:bg", "type": "VideoItem", "layer": 0, "frame": 0,
             "length": 900, "source_path": "C:/Videos/play.mp4", "text": "x", "revision": "r0"},
            {"item_id": "native:line", "type": "VoiceItem", "layer": 7, "frame": 0, "length": 80, "text": "こんにちは", "revision": "r1"},
            {"item_id": "native:cap", "type": "TextItem", "layer": 9, "frame": 0, "length": 90, "text": "こんにちは", "revision": "r2"},
            {"item_id": "native:extra", "type": "AudioItem", "layer": 1, "frame": 0, "length": 30, "text": "bgm.wav"},
        ]
        replay = editplan.replay_record(parsed, current, record)
        self.assertTrue(replay["replayed"])
        self.assertEqual(replay["added"], 0)
        preview = editplan.diff_plan(parsed, current, record, ["ゆっくり霊夢"])
        self.assertEqual(preview["kept"], 3)
        self.assertEqual(preview["added"], 0)
        self.assertTrue(any(w["code"] == "EXTRA_ITEM" for w in preview["warnings"]))

        missing = [item for item in current if item["item_id"] != "native:cap"]
        self.assertIsNone(editplan.replay_record(parsed, missing, record))
        reconciled = editplan.diff_plan(parsed, missing, record, ["ゆっくり霊夢"])
        self.assertEqual(reconciled["added"], 1)
        self.assertEqual(reconciled["ops"][2]["id"], "cap-1")

    def test_unknown_character_is_a_structured_warning(self):
        parsed = editplan.parse_plan(sample_plan())
        preview = editplan.diff_plan(parsed, [], None, ["ゆっくり魔理沙"])
        self.assertFalse(preview["passed"])
        self.assertTrue(any(w["code"] == "CHARACTER_UNKNOWN" for w in preview["warnings"]))

    def test_overlap_inside_the_plan_is_reported(self):
        parsed = editplan.parse_plan({"plan": {"scenes": [{"id": "s", "items": [
            {"id": "a", "type": "text", "text": "one", "layer": 1, "frame": 0, "length": 50},
            {"id": "b", "type": "text", "text": "two", "layer": 1, "frame": 10, "length": 50},
        ]}]}})
        preview = editplan.diff_plan(parsed, [])
        self.assertTrue(any(w["code"] == "OVERLAP" for w in preview["warnings"]))

    def test_edit_state_is_a_single_scene(self):
        state = editplan.to_edit_state([
            {"item_id": "native:a", "type": "VoiceItem", "layer": 7, "frame": 3, "length": 10, "text": "hi"}
        ])
        self.assertEqual(state["scenes"][0]["id"], "timeline")
        self.assertEqual(state["scenes"][0]["items"][0]["type"], "voice")

    def test_changed_binding_is_not_replayed(self):
        plan = editplan.parse_plan(one_text_plan())
        current = [{"item_id": "native:caption", "revision": "r2"}]
        self.assertIsNone(editplan.replay_record(plan, current, one_text_record()))
        conflict = editplan.binding_conflict(plan, current, one_text_record())
        self.assertEqual(conflict["error_code"], "EDIT_STATE_CONFLICT")
        self.assertEqual(conflict["conflicts"][0]["id"], "caption")

    def test_missing_binding_can_be_reconciled(self):
        plan = editplan.parse_plan(one_text_plan())
        self.assertIsNone(editplan.binding_conflict(plan, [], one_text_record()))
        self.assertEqual(editplan.diff_plan(plan, [], one_text_record())["added"], 1)

    def test_unbound_content_at_wrong_frame_is_a_conflict(self):
        plan = editplan.parse_plan(one_text_plan())
        current = [{"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                    "text": "hello", "frame": 5, "layer": 1, "length": 10}]
        preview = editplan.diff_plan(plan, current)
        self.assertFalse(preview["passed"])
        self.assertEqual(preview["warnings"][0]["code"], "CONTENT_STATE_CONFLICT")

    def test_windows_source_path_is_reused_despite_slash_case_and_display_text(self):
        parsed = editplan.parse_plan(one_video_plan())
        for host_field in ("source_path", "path", "source", "text"):
            host = video_item()
            if host_field != "source_path":
                host[host_field] = host.pop("source_path")
            with self.subTest(host_field=host_field):
                preview = editplan.diff_plan(parsed, [host])
                self.assertTrue(preview["passed"])
                self.assertEqual(preview["added"], 0)
                self.assertEqual(preview["ops"][0]["item_id"], "native:clip")

    def test_posix_media_identity_remains_case_sensitive(self):
        item = video_item(source_path="/tmp/Media/clip.mp4")
        self.assertNotEqual(editplan.current_fingerprint(item),
                            editplan.current_fingerprint({**item, "source_path": "/tmp/media/clip.mp4"}))

    def test_unidentified_media_does_not_block_distinct_placement_or_source(self):
        parsed = editplan.parse_plan(one_video_plan())
        for host in (video_item(source_path=None, layer=2),
                     video_item(source_path=None, frame=20),
                     video_item(source_path=None, length=20),
                     video_item(source_path="C:/Other/play.mp4")):
            with self.subTest(host=host):
                preview = editplan.diff_plan(parsed, [host])
                self.assertTrue(preview["passed"], preview)
                self.assertEqual(preview["added"], 1)

    def test_verified_media_is_reused_when_another_source_is_unavailable(self):
        parsed = editplan.parse_plan(one_video_plan())
        current = [video_item("native:unknown", source_path=None), video_item()]
        preview = editplan.diff_plan(parsed, current)
        self.assertTrue(preview["passed"], preview)
        self.assertEqual(preview["added"], 0)
        self.assertEqual(preview["ops"][0]["item_id"], "native:clip")

    def test_repeated_media_is_reused_only_if_explicit_location_selects_one_item(self):
        parsed = editplan.parse_plan(one_video_plan())
        existing = video_item()
        for unrelated in (video_item("native:later", frame=12), video_item("native:longer", length=15)):
            with self.subTest(unrelated=unrelated["item_id"]):
                preview = editplan.diff_plan(parsed, [unrelated, existing])
                self.assertTrue(preview["passed"])
                self.assertEqual(preview["added"], 0)
                self.assertEqual(preview["ops"][0]["item_id"], existing["item_id"])

    def test_implicit_operation_cannot_hide_an_ambiguous_explicit_match(self):
        request = one_video_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "later-clip", "frame": 20})
        existing = [video_item("native:one", frame=20), video_item("native:two", frame=20)]

        preview = editplan.diff_plan(editplan.parse_plan(request), existing)
        conflicts = [warning for warning in preview["warnings"]
                     if warning["code"] == "CONTENT_STATE_CONFLICT"]
        self.assertFalse(preview["passed"])
        self.assertEqual([(warning["id"], warning["candidate_item_ids"]) for warning in conflicts],
                         [("later-clip", ["native:one", "native:two"])])

    def test_unspecified_length_cannot_hide_an_ambiguous_length_match(self):
        request = one_video_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "specified-length"})
        planned[0].pop("length")
        existing = [video_item("native:one", frame=20), video_item("native:two", frame=40)]

        preview = editplan.diff_plan(editplan.parse_plan(request), existing)

        conflicts = [warning for warning in preview["warnings"]
                     if warning["code"] == "CONTENT_STATE_CONFLICT"]
        self.assertFalse(preview["passed"])
        self.assertEqual([(warning["id"], warning["candidate_item_ids"]) for warning in conflicts],
                         [("specified-length", ["native:one", "native:two"])])

    def test_specified_frame_has_priority_over_length_only_match(self):
        request = one_video_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "positioned", "frame": 20})
        existing = [video_item("native:positioned", frame=20), video_item("native:spare")]

        preview = editplan.diff_plan(editplan.parse_plan(request), existing)

        self.assertTrue(preview["passed"], preview)
        self.assertEqual([(op["id"], op["item_id"]) for op in preview["ops"]],
                         [("clip", "native:spare"), ("positioned", "native:positioned")])

    def test_added_item_verification_checks_identity_and_revision(self):
        detail = {"id": "caption", "op": "add", "item_id": "native:caption",
                  "result": {"revision": "r1", "frame": 0, "layer": 1, "length": 10}}
        self.assertEqual(editplan.verify_applied_items([detail], []), [
            {"id": "caption", "item_id": "native:caption", "reason": "ITEM_NOT_UNIQUE"}])
        current = [{"item_id": "native:caption", "revision": "r2", "frame": 0,
                    "layer": 1, "length": 10}]
        self.assertEqual(editplan.verify_applied_items([detail], current)[0]["fields"], ["revision"])


class EditPlanDispatchTests(unittest.IsolatedAsyncioTestCase):
    async def test_edit_plan_and_script_share_the_write_reservation(self):
        script = {
            "action": "add_script",
            "append_after_existing": True,
            "lines": [{"character": "ゆっくり霊夢", "text": "script line", "layer": 7}],
        }
        plan = one_voice_plan(frame=0)
        edit = {"action": "apply_edit", **plan}
        for first, second, preview, busy in (
            (script, edit, {"action": "plan_edit", **plan}, "EDIT_PLAN_IN_PROGRESS"),
            (edit, script, {**script, "dry_run": True}, "SCRIPT_IN_PROGRESS"),
        ):
            with self.subTest(first=first["action"]):
                await self._check_script_and_edit_plan_overlap(first, second, preview, busy)

    async def _check_script_and_edit_plan_overlap(self, first, second, preview, busy):
        writing = asyncio.Event()
        finish_write = asyncio.Event()
        items = []
        writes = []

        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": [{"name": "ゆっくり霊夢"}]}
            self.assertEqual(path, "/items")
            return {"success": True, "items": list(items), "count": len(items),
                    "timeline_id": ROLLBACK_TIMELINE_ID}

        async def post(path, body, **_options):
            self.assertEqual(path, "/items/voice")
            writes.append(body)
            item = {**body, "type": "VoiceItem", "item_id": f"native:{len(writes)}",
                    "revision": "r1", "length": 20}
            if len(writes) == 1:
                writing.set()
                await finish_write.wait()
            items.append(item)
            return {"success": True, **item}

        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=get)),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post))):
            pending = asyncio.create_task(server.dispatch(first))
            try:
                await asyncio.wait_for(writing.wait(), timeout=5)
                result = await asyncio.wait_for(server.dispatch(second), timeout=5)
                self.assertEqual(result.get("error_code"), busy, result)
                self.assertEqual(result["added"], 0)
                self.assertTrue((await server.dispatch(preview))["dry_run"])
                self.assertEqual(len(writes), 1)
            finally:
                finish_write.set()
                completed = await asyncio.wait_for(pending, timeout=5)

            self.assertTrue(completed["success"], completed)
            if second["action"] == "add_script":
                retried = await server.dispatch(second)
                self.assertTrue(retried["verified"], retried)
                self.assertEqual([(item["frame"], item["layer"]) for item in items], [(0, 7), (20, 7)])

    async def test_concurrent_apply_and_reconcile_share_the_edit_key_until_binding_is_saved(self):
        save_started = asyncio.Event()
        finish_save = asyncio.Event()
        native_items = []
        saved_bindings = []
        additions = []

        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"success": True, "items": list(native_items)}
            if path == "/edits/state":
                return {"success": True, "bindings": list(saved_bindings)}
            raise AssertionError(path)

        async def post(path, body, **options):
            if path == "/items/text":
                additions.append(body)
                item = {"item_id": f"native:{len(additions)}", "revision": "r1", "type": "TextItem",
                        **{field: body[field] for field in ("text", "frame", "layer", "length")}}
                native_items.append(item)
                return {"success": True, **item}
            if path == "/edits/bindings":
                if not save_started.is_set():
                    save_started.set()
                    await finish_save.wait()
                saved_bindings[:] = [body]
                return {"success": True}
            raise AssertionError(path)

        request = one_text_plan()
        resume = {"action": "reconcile_edit", "plan": {**request["plan"], "idempotency_key": "edit-1"}}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=get)),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post))):
            first = asyncio.create_task(server.dispatch({"action": "apply_edit", **request}))
            try:
                await asyncio.wait_for(save_started.wait(), timeout=5)
                concurrent = await server.dispatch(resume)
                preview = await server.dispatch({"action": "plan_edit", **request})
            finally:
                finish_save.set()
                applied = await first
            replay = await server.dispatch(resume)

        self.assertEqual(concurrent.get("error_code"), "EDIT_PLAN_IN_PROGRESS", concurrent)
        self.assertTrue(preview["dry_run"])
        self.assertTrue(applied["success"], applied)
        self.assertTrue(replay["replayed"], replay)
        self.assertEqual(len(additions), 1)

    async def test_cancelled_edit_keeps_the_key_while_yymm4_adds_an_item(self):
        add_started = asyncio.Event()
        finish_add = asyncio.Event()
        native_items = []
        saved_bindings = []
        additions = []

        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"success": True, "items": list(native_items)}
            if path == "/edits/state":
                return {"success": True, "bindings": list(saved_bindings)}
            raise AssertionError(path)

        async def native_add(body):
            additions.append(body)
            add_started.set()
            await finish_add.wait()
            item = {"item_id": f"native:{len(additions)}", "revision": "r1", "type": "TextItem",
                    **{field: body[field] for field in ("text", "frame", "layer", "length")}}
            native_items.append(item)
            return {"success": True, **item}

        async def post(path, body, **options):
            if path == "/items/text":
                if add_started.is_set():
                    raise AssertionError("YMM4 got a second add before the first settled")
                return await asyncio.shield(native_add(body))
            if path == "/edits/bindings":
                saved_bindings[:] = [body]
                return {"success": True}
            raise AssertionError(path)

        request = one_text_plan()
        reconcile = {"action": "reconcile_edit", **request}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=get)),
              patch.object(server, "ymm4_post", AsyncMock(side_effect=post))):
            pending = asyncio.create_task(server.dispatch({"action": "apply_edit", **request}))
            try:
                await asyncio.wait_for(add_started.wait(), timeout=5)
                pending.cancel()
                with self.assertRaises(asyncio.CancelledError):
                    await pending
                # Await a retry while the host add is blocked. On the old
                # implementation it reaches YMM4 and starts another add.
                concurrent = await asyncio.wait_for(server.dispatch(reconcile), timeout=5)
                self.assertEqual(concurrent.get("error_code"), "EDIT_PLAN_IN_PROGRESS", concurrent)
                worker = server._active_edit_plan
            finally:
                finish_add.set()
            applied = await asyncio.wait_for(worker, timeout=5)
            replay = await server.dispatch(reconcile)

        self.assertTrue(applied["success"], applied)
        self.assertTrue(replay["replayed"], replay)
        self.assertEqual(len(additions), 1)

    async def test_concurrent_plans_with_different_or_missing_keys_cannot_add_duplicates(self):
        for initial_key, competing_key in (("edit-1", "other"), ("edit-1", None), (None, "other"), (None, None)):
            with self.subTest(initial_key=initial_key, competing_key=competing_key):
                add_started = asyncio.Event()
                finish_add = asyncio.Event()
                native_items = []
                first_request = {"action": "apply_edit", "plan": one_text_plan()["plan"]}
                competing_request = {"action": "reconcile_edit", "plan": one_text_plan()["plan"]}
                if initial_key is not None:
                    first_request["idempotency_key"] = initial_key
                if competing_key is not None:
                    competing_request["idempotency_key"] = competing_key

                async def get(path):
                    if path == "/characters":
                        return {"success": True, "characters": []}
                    if path == "/items":
                        return {"success": True, "items": list(native_items)}
                    if path == "/edits/state":
                        return {"success": True, "bindings": []}
                    raise AssertionError(path)

                async def post(path, body, **unused):
                    if path == "/edits/bindings":
                        return {"success": True}
                    self.assertEqual(path, "/items/text")
                    self.assertFalse(add_started.is_set(), "a second plan reached the native add")
                    add_started.set()
                    await finish_add.wait()
                    item = {"item_id": "native:caption", "revision": "r1", "type": "TextItem", **body}
                    native_items.append(item)
                    return {"success": True, **item}

                with (patch.object(server, "ymm4_get", AsyncMock(side_effect=get)) as reads,
                      patch.object(server, "ymm4_post", AsyncMock(side_effect=post)) as writes):
                    first = asyncio.create_task(server.dispatch(first_request))
                    try:
                        await asyncio.wait_for(add_started.wait(), timeout=5)
                        read_count = reads.await_count
                        concurrent = await asyncio.wait_for(server.dispatch(competing_request), timeout=5)
                        self.assertEqual(concurrent["error_code"], "EDIT_PLAN_IN_PROGRESS")
                        self.assertEqual(reads.await_count, read_count)
                    finally:
                        finish_add.set()
                        applied = await first
                    recovered = await server.dispatch(competing_request)
                self.assertTrue(applied["success"], applied)
                self.assertTrue(recovered["success"], recovered)
                self.assertEqual((recovered["added"], recovered["kept"]), (0, 1))
                self.assertEqual([call.args[0] for call in writes.await_args_list].count("/items/text"), 1)

    async def test_cancelled_edit_before_write_wins_when_last_preflight_read_finishes_first(self):
        binding_started = asyncio.Event()
        binding = asyncio.get_running_loop().create_future()

        async def load_binding(_key):
            binding_started.set()
            return await binding

        request = {"action": "apply_edit", **one_text_plan()}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  {"characters": []}, {"items": []}])),
              patch.object(server, "_load_edit_binding", side_effect=load_binding),
              patch.object(server, "ymm4_post", AsyncMock(return_value={
                  "success": False, "error_code": "TEST_UNEXPECTED_WRITE"})) as post):
            pending = asyncio.create_task(server.dispatch(request))
            try:
                await asyncio.wait_for(binding_started.wait(), timeout=5)
                worker = server._active_edit_plan
                # Queue the worker's continuation before the caller can resume.
                binding.set_result(None)
                pending.cancel()
                with self.assertRaises(asyncio.CancelledError):
                    await pending
                await asyncio.wait_for(worker, timeout=5)
            finally:
                if not pending.done():
                    pending.cancel()
                    await asyncio.gather(pending, return_exceptions=True)
            post.assert_not_awaited()
            self.assertIsNone(server._active_edit_plan)

    async def test_cancelled_edit_before_the_first_write_releases_the_key(self):
        host_started = asyncio.Event()

        async def get(_path):
            host_started.set()
            await asyncio.Future()

        request = {"action": "apply_edit", **one_text_plan()}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            pending = asyncio.create_task(server.dispatch(request))
            try:
                await asyncio.wait_for(host_started.wait(), timeout=5)
            finally:
                pending.cancel()
                with self.assertRaises(asyncio.CancelledError):
                    await pending

        unavailable = {"success": False, "error_code": "ITEMS_UNAVAILABLE"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[{"characters": []}, unavailable])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch(request)
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_reconcile_dry_run_never_silently_applies(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            with self.assertRaisesRegex(ValueError, "plan_edit"):
                await server.dispatch({"action": "reconcile_edit", **one_text_plan(),
                                       "dry_run": True})
        get.assert_not_awaited()
        post.assert_not_awaited()

    async def test_plan_edit_rejects_conflicting_dry_run_false(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaisesRegex(ValueError, "apply_edit"):
                await server.dispatch({"action": "plan_edit", **one_text_plan(),
                                       "dry_run": False})
            get.assert_not_awaited()

    async def test_expected_snapshot_hash_stops_stale_apply_before_post(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": [{"name": "ゆっくり霊夢"}]},
                {"items": [{"item_id": "changed", "revision": "r2"}]}])) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "apply_edit", **sample_plan(),
                                            "expected_snapshot_hash": editplan.snapshot_hash([])})
        self.assertEqual(result["error_code"], "SNAPSHOT_HASH_MISMATCH")
        self.assertEqual(get.await_count, 2)
        post.assert_not_awaited()

    async def test_reviewed_plan_cannot_be_applied_to_an_identical_different_timeline(self):
        first = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        second = {**first, "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": []}, first, {"bindings": []},
                {"characters": []}, second, {"bindings": []}, second, second,
        ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            reviewed = await server.dispatch({"action": "plan_edit", **one_text_plan()})
            result = await server.dispatch({"action": "apply_edit", **one_text_plan(),
                                            "expected_snapshot_hash": reviewed["snapshot_hash"]})
        self.assertEqual(result["error_code"], "SNAPSHOT_HASH_MISMATCH")
        self.assertNotEqual(result["expected_snapshot_hash"], result["actual_snapshot_hash"])
        post.assert_not_awaited()

    async def test_reviewed_snapshot_rejects_a_legacy_media_path_change_before_writes(self):
        item = video_item(layer=2)
        del item["source_path"]
        for alias in ("path", "source"):
            with self.subTest(alias=alias):
                original = {**item, alias: "C:/Videos/before.mp4"}
                changed = {**item, alias: "C:/Videos/after.mp4"}
                gets = [{"characters": []}, {"items": [original]},
                        {"success": True, "exists": True}, {"items": [changed]},
                        {"items": [changed, video_item("native:new")]}]
                with (
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                    patch.object(server, "ymm4_post", AsyncMock(
                        return_value={**video_item("native:new"), "success": True})) as post,
                ):
                    result = await server.dispatch({"action": "apply_edit", **one_video_plan(),
                                                    "expected_snapshot_hash": editplan.snapshot_hash([original])})
                self.assertEqual(result.get("error_code"), "SNAPSHOT_HASH_MISMATCH")
                self.assertFalse(result["rolled_back"])
                post.assert_not_awaited()

    async def test_reviewed_snapshot_is_rechecked_after_media_and_project_validation(self):
        initial_hash = editplan.snapshot_hash([])
        changed = [video_item()]
        for action in ("apply_edit", "reconcile_edit"):
            gets = [{"characters": []}, {"items": []}, {"success": True, "exists": True},
                    {"success": True, "fps": 30}, {"items": changed}]
            with self.subTest(action=action), \
                 patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)) as get, \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({"action": action, **one_video_plan(),
                                                "check_project_settings": True,
                                                "expected_snapshot_hash": initial_hash})
            self.assertEqual(result["error_code"], "SNAPSHOT_HASH_MISMATCH")
            self.assertEqual(result["expected_snapshot_hash"], initial_hash)
            self.assertEqual(result["actual_snapshot_hash"], editplan.snapshot_hash(changed))
            self.assertFalse(result["rolled_back"])
            self.assertEqual(get.await_args.args, ("/items",))
            self.assertEqual(get.await_args_list[-2].args, ("/project",))
            post.assert_not_awaited()

    async def test_reviewed_snapshot_unavailable_after_preflight_stops_apply(self):
        gets = [{"characters": []}, {"items": []}, {"success": True, "exists": True},
                {"success": False, "error_code": "ITEMS_UNAVAILABLE"}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "apply_edit", **one_video_plan(),
                                            "expected_snapshot_hash": editplan.snapshot_hash([])})
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")
        self.assertFalse(result["rolled_back"])
        post.assert_not_awaited()

    async def test_matching_snapshot_after_preflight_allows_addition(self):
        item = video_item()
        gets = [{"characters": []}, {"items": []}, {"success": True, "exists": True},
                {"items": []}, {"items": [item]}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)) as get, \
             patch.object(server, "ymm4_post", AsyncMock(return_value={**item, "success": True})) as post:
            result = await server.dispatch({"action": "apply_edit", **one_video_plan(),
                                            "expected_snapshot_hash": editplan.snapshot_hash([])})
        self.assertTrue(result["success"])
        self.assertEqual(result["added"], 1)
        self.assertEqual(get.await_count, 5)
        post.assert_awaited_once()

    async def test_reviewed_snapshot_rejects_incomplete_or_switched_inventory(self):
        initial = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        initial_hash = editplan.bind_snapshot_hash(editplan.snapshot_hash([]), initial["timeline_id"])
        for after, code in (
            ({**initial, "items": [video_item()], "count": 1}, "SNAPSHOT_HASH_MISMATCH"),
            ({**initial, "count": 1}, "ITEMS_INVENTORY_INCOMPLETE"),
            ({**initial, "timeline_id": "timeline:" + "b" * 32}, "TIMELINE_CHANGED"),
            ({"items": [], "count": 0}, "TIMELINE_ID_UNAVAILABLE"),
        ):
            for action in ("apply_edit", "reconcile_edit"):
                with self.subTest(action=action, code=code):
                    expected = video_item()
                    gets = [{"characters": []}, initial, {"success": True, "exists": True},
                            after, {**initial, "items": [expected], "count": 1}]
                    with (
                        patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                        patch.object(server, "ymm4_post", AsyncMock(return_value={
                            **expected, "success": True})) as post,
                    ):
                        result = await server.dispatch({"action": action, **one_video_plan(),
                                                        "expected_snapshot_hash": initial_hash})
                    post.assert_not_awaited()
                    self.assertEqual(result["error_code"], code)
                    self.assertFalse(result["rolled_back"])
                    if code == "SNAPSHOT_HASH_MISMATCH":
                        self.assertEqual(result["expected_snapshot_hash"], initial_hash)
                        self.assertEqual(result["actual_snapshot_hash"], editplan.bind_snapshot_hash(
                            editplan.snapshot_hash(after["items"]), initial["timeline_id"]))

    async def test_expected_plan_hash_mismatch_stops_before_host_call(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "apply_edit", **sample_plan(),
                                            "expected_plan_hash": "0" * 64})
        self.assertEqual(result["error_code"], "PLAN_HASH_MISMATCH")
        self.assertEqual(len(result["actual_plan_hash"]), 64)
        get.assert_not_awaited()
        post.assert_not_awaited()

    async def test_changed_timing_or_rollback_policy_invalidates_preview(self):
        original = one_text_plan()
        item = original["plan"]["scenes"][0]["items"][0]
        item["length"] = 1
        get_preview, post_preview = self._patches([], [], {"success": True})
        with get_preview, post_preview:
            preview = await server.dispatch({"action": "plan_edit", **original})

        for field in ("frame", "length", "atomic_scenes"):
            args = one_text_plan()
            changed_item = args["plan"]["scenes"][0]["items"][0]
            changed_item["length"] = 1
            if field == "atomic_scenes":
                args[field] = False
            else:
                del changed_item[field]
            for action in ("apply_edit", "reconcile_edit"):
                with self.subTest(field=field, action=action), \
                     patch.object(server, "ymm4_get", new_callable=AsyncMock) as get, \
                     patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                    result = await server.dispatch({"action": action, **args,
                                                    "expected_plan_hash": preview["plan_hash"]})
                    self.assertEqual(result["error_code"], "PLAN_HASH_MISMATCH")
                    get.assert_not_awaited()
                    post.assert_not_awaited()

    async def test_actual_voice_length_stops_next_scene_before_overlap(self):
        args = {"action": "apply_edit", "plan": {"scenes": [
            {"id": "intro", "items": [{"id": "voice", "type": "voice",
                                       "character": "A", "text": "hi", "frame": 0}]},
            {"id": "next", "items": [{"id": "title", "type": "text",
                                      "text": "next", "length": 10}]},
        ]}}
        async def get(path):
            if path == "/characters": return {"success": True, "characters": [{"name": "A"}]}
            if path == "/items": return {"success": True, "items": []}
            raise AssertionError(path)
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value={
                 "success": True, "item_id": "native:voice", "revision": "r1",
                 "frame": 0, "layer": 0, "length": 100})) as post:
            result = await server.dispatch(args)
        self.assertEqual(result["error_code"], "SCENE_BOUNDARY_CONFLICT")
        self.assertEqual(result["committed_scenes"], ["intro"])
        self.assertEqual((result["actual_end_frame"], result["next_start_frame"]), (100, 30))
        post.assert_awaited_once()

    async def test_project_settings_gate_blocks_wrong_fps_before_edit(self):
        async def get(path):
            if path == "/characters": return {"success": True, "characters": []}
            if path == "/items": return {"success": True, "items": []}
            if path == "/edits/state": return {"success": True, "bindings": []}
            if path == "/project": return {"success": True, "fps": 60}
            raise AssertionError(path)
        args = {**one_text_plan(), "check_project_settings": True}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            preview = await server.dispatch({"action": "plan_edit", **args})
            applied = await server.dispatch({"action": "apply_edit", **args})
        self.assertFalse(preview["passed"])
        self.assertEqual(preview["warnings"][-1]["code"], "PROJECT_SETTINGS_MISMATCH")
        self.assertEqual(applied["error_code"], "PROJECT_SETTINGS_MISMATCH")
        post.assert_not_awaited()

    def _patches(self, items, characters, posts, bindings=None):
        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": characters}
            if path == "/items":
                current = items() if callable(items) else items
                return {"success": True, "items": current, "count": len(current),
                        "timeline_id": ROLLBACK_TIMELINE_ID}
            if path == "/edits/state":
                return {"success": True, "bindings": bindings or []}
            if path.startswith("/media/info?path="):
                return {"success": True, "exists": True}
            raise AssertionError(path)

        return patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
            server, "ymm4_post", AsyncMock(side_effect=posts) if callable(posts) or isinstance(posts, list)
            else AsyncMock(return_value=posts))

    async def test_plan_edit_never_posts(self):
        get, post = self._patches([], [{"name": "ゆっくり霊夢"}], {"success": True})
        with get, post as posted:
            result = await server.dispatch({"action": "plan_edit", **sample_plan()})
            posted.assert_not_awaited()
        self.assertTrue(result["dry_run"])
        self.assertEqual(result["added"], 3)

    async def test_unknown_existing_voice_character_prevents_write_on_apply_and_reconcile(self):
        get, post = self._patches([voice_item()], [{"name": "ゆっくり霊夢"}], {"success": True})
        with get, post as posted:
            for action in ("apply_edit", "reconcile_edit"):
                with self.subTest(action=action):
                    result = await server.dispatch({"action": action, "dry_run": False,
                                                    **one_voice_plan(frame=0)})
                    self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
                    self.assertEqual(result["conflicts"][0]["reason"], "VOICE_CHARACTER_UNAVAILABLE")
            posted.assert_not_awaited()

    async def test_unconfirmed_reused_voice_timing_stops_later_edits(self):
        request = {**one_voice_plan(), "idempotency_key": "reuse-voice"}
        request["plan"]["scenes"][0]["items"].append(
            {"id": "caption", "type": "text", "text": "after the voice", "layer": 9, "length": 15})
        original = voice_item(character="ゆっくり霊夢")
        record = {"idempotency_key": request["idempotency_key"],
                  "plan_hash": editplan.plan_hash(editplan.parse_plan(request)),
                  "items": [{"id": "line", "item_id": original["item_id"], "revision": "r1"}]}
        for timing in ({"length": 0}, {"frame": None}, {"length": True},
                       {"frame": 2_147_483_647}, {"length": None}):
            for bindings in ([], [record]):
                with self.subTest(timing=timing, saved_binding=bool(bindings)):
                    current = {**original, **timing}
                    for action in ("plan_edit", "apply_edit", "reconcile_edit"):
                        with (
                            self.subTest(action=action),
                            patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                                {"characters": [{"name": "ゆっくり霊夢"}]},
                                {"items": [current]}, {"bindings": bindings},
                            ])),
                            patch.object(server, "ymm4_post", AsyncMock(return_value={"success": False})) as post,
                        ):
                            result = await server.dispatch({"action": action, **request})
                        post.assert_not_awaited()
                        if action == "plan_edit":
                            self.assertFalse(result["passed"], result)
                            conflicts = result["warnings"]
                        else:
                            self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
                            conflicts = result["conflicts"]
                        conflict = next(row for row in conflicts if row.get("reason") == "VOICE_TIMING_UNVERIFIED")
                        self.assertEqual(conflict["item_id"], original["item_id"])

    async def test_unconfirmed_reused_text_timing_stops_later_edits(self):
        request = one_text_plan()
        items = request["plan"]["scenes"][0]["items"]
        del items[0]["frame"]
        del items[0]["length"]
        items.append({"id": "next", "type": "text", "text": "next line", "layer": 1, "length": 10})
        original = {"item_id": "native:caption", "type": "TextItem", "text": "hello",
                    "layer": 1, "frame": 30, "revision": "r1"}
        record = {"idempotency_key": request["idempotency_key"],
                  "plan_hash": editplan.plan_hash(editplan.parse_plan(request)),
                  "items": [{"id": "caption", "item_id": original["item_id"], "revision": "r1"}]}
        for timing in ({}, {"length": False}, {"length": 0}, {"length": 2_147_483_647},
                       {"length": 40, "layer": True}):
            current = {**original, **timing}
            for bindings in ([], [record]):
                for action in ("plan_edit", "apply_edit", "reconcile_edit"):
                    with self.subTest(timing=timing, saved_binding=bool(bindings), action=action):
                        get, post = self._patches([current], [], {"success": False}, bindings)
                        with get, post as posted:
                            result = await server.dispatch({"action": action, **request})
                        posted.assert_not_awaited()
                        if action == "plan_edit":
                            self.assertFalse(result["passed"])
                            warnings = result["warnings"]
                        else:
                            self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
                            warnings = result["conflicts"]
                        issue = next(row for row in warnings if row.get("reason") == "ITEM_TIMING_UNVERIFIED")
                        self.assertEqual(issue["item_id"], original["item_id"])

    async def test_valid_reused_text_timing_sets_the_next_item_frame(self):
        request = one_text_plan()
        request["plan"]["gap"] = 3
        planned = request["plan"]["scenes"][0]["items"]
        del planned[0]["frame"]
        del planned[0]["length"]
        planned.append({"id": "next", "type": "text", "text": "next line", "layer": 1, "length": 10})
        current = [{"item_id": "native:caption", "type": "TextItem", "text": "hello",
                    "layer": 1, "frame": 30, "length": 40, "revision": "r1"}]

        async def post(path, body, **unused):
            if path == "/edits/bindings":
                return {"success": True}
            self.assertEqual(path, "/items/text")
            self.assertEqual(body["frame"], 73)
            added = {**body, "item_id": "native:next", "revision": "r2", "type": "TextItem"}
            current.append(added)
            return {"success": True, **added}

        get, writes = self._patches(current, [], post)
        with get, writes:
            result = await server.dispatch({"action": "apply_edit", **request})
        self.assertTrue(result["success"], result)
        self.assertEqual((result["kept"], result["added"]), (1, 1))

    async def test_inconsistent_reused_end_frame_blocks_planning_and_replay(self):
        request = one_text_plan()
        original = {"item_id": "native:caption", "type": "TextItem", "text": "hello",
                    "layer": 1, "frame": 0, "length": 10, "revision": "r1"}
        for fields, expected_field in (
                ({"endFrame": 9}, "endFrame"),
                ({"end_frame": 10, "endFrame": 10.0}, "endFrame"),
                ({"endFrame": 10, "end_frame": None}, "end_frame"),
                ({"endFrame": 10, "end_frame": 10}, None)):
            for bindings in ([], [one_text_record()]):
                for action in ("plan_edit", "apply_edit", "reconcile_edit"):
                    with self.subTest(fields=fields, binding=bool(bindings), action=action):
                        get, writes = self._patches([{**original, **fields}], [], {"success": True}, bindings)
                        with get, writes as post:
                            result = await server.dispatch({"action": action, **request})
                        if expected_field:
                            post.assert_not_awaited()
                            if action == "plan_edit" and not bindings:
                                self.assertFalse(result["passed"], result)
                                self.assertIn("ITEM_TIMING_UNVERIFIED",
                                              {row.get("reason") for row in result["warnings"]})
                            else:
                                self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT", result)
                        elif action == "plan_edit":
                            post.assert_not_awaited()
                            self.assertTrue(result["passed"], result)
                        elif bindings:
                            post.assert_not_awaited()
                            self.assertTrue(result["replayed"], result)
                        else:
                            self.assertTrue(result["success"], result)
                            self.assertEqual(result["added"], 0)

    async def test_reused_text_timing_drift_cannot_be_saved_as_a_binding(self):
        for action in ("apply_edit", "reconcile_edit"):
            for field, value in (("frame", 31), ("layer", 2), ("length", 45), ("length", None)):
                with self.subTest(action=action, field=field, value=value):
                    request = one_text_plan()
                    planned = request["plan"]["scenes"][0]["items"]
                    del planned[0]["frame"]
                    del planned[0]["length"]
                    planned.append({"id": "next", "type": "text", "text": "next line",
                                    "layer": 1, "length": 10})
                    current = [{"item_id": "native:caption", "type": "TextItem", "text": "hello",
                                "layer": 1, "frame": 30, "length": 40, "revision": "r1"}]

                    async def post(path, body, **unused):
                        if path == "/edits/bindings":
                            return {"success": True}
                        self.assertEqual(path, "/items/text")
                        self.assertEqual(body["frame"], 70)
                        current[0] = {**current[0], field: value}
                        added = {**body, "item_id": "native:next", "revision": "r2", "type": "TextItem"}
                        current.append(added)
                        return {"success": True, **added}

                    get, writes = self._patches(current, [], post)
                    with get, writes as posted:
                        result = await server.dispatch({"action": action, **request})
                    self.assertEqual(result.get("error_code"), "EDIT_VERIFY_FAILED", result)
                    self.assertEqual(result["verification_failures"], [{
                        "id": "caption", "item_id": "native:caption",
                        "reason": "STATE_MISMATCH", "fields": [field],
                    }])
                    self.assertTrue(result["outcome_unknown"])
                    posted.assert_awaited_once()

    async def test_ambiguous_media_prevents_new_writes_in_apply_and_reconcile(self):
        current = [video_item(), video_item("native:duplicate")]
        for action in ("apply_edit", "reconcile_edit"):
            get, post = self._patches(current, [], {"success": True})
            with self.subTest(action=action), get, post as posted:
                result = await server.dispatch({"action": action, **one_video_plan()})
                posted.assert_not_awaited()
            self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
            self.assertEqual(result["conflicts"][0]["candidate_item_ids"],
                             ["native:clip", "native:duplicate"])

    async def test_unconfirmed_reused_media_duration_stops_later_edits(self):
        request = one_video_plan()
        request["plan"]["gap"] = 1
        planned = request["plan"]["scenes"][0]["items"]
        del planned[0]["length"]
        planned.append({"id": "after", "type": "text", "text": "next", "length": 10})
        for timing in ({"length": None}, {"length": 0}, {"length": True}, {"length": 2_147_483_647}):
            # The missing / unreadable duration is the only reason not to
            # reuse this matching video as the anchor for the next item.
            existing = video_item(**timing)
            for action in ("plan_edit", "apply_edit", "reconcile_edit"):
                with self.subTest(timing=timing, action=action):
                    get, patch_post = self._patches([existing], [], {"success": False})
                    with get, patch_post as post:
                        result = await server.dispatch({"action": action, **request})
                    post.assert_not_awaited()
                    if action == "plan_edit":
                        self.assertFalse(result["passed"])
                        warnings = result["warnings"]
                    else:
                        self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
                        warnings = result["conflicts"]
                    self.assertIn("MEDIA_TIMING_UNVERIFIED", {row.get("reason") for row in warnings})

    async def test_unconfirmed_new_media_duration_does_not_place_a_following_item(self):
        request = one_video_plan()
        request["plan"]["gap"] = 1
        planned = request["plan"]["scenes"][0]["items"]
        del planned[0]["length"]
        planned.append({"id": "after", "type": "text", "text": "next", "length": 10})
        for actual_length in (None, False, 0, 2_147_483_647):
            with self.subTest(actual_length=actual_length):
                mutations = []

                async def reply(path, body, **kwargs):
                    mutations.append(path)
                    if path == "/items/video":
                        return {"success": True, "item_id": "native:clip", "revision": "r1",
                                "frame": 0, "layer": 1, "length": actual_length}
                    return {"success": False}

                get, post = self._patches([], [], reply)
                with get, post:
                    result = await server.dispatch({"action": "apply_edit", **request})
                self.assertEqual(mutations, ["/items/video"])
                self.assertEqual(result["error_code"], "EDIT_ADD_PLACEMENT_UNVERIFIED")
                self.assertTrue(result["outcome_unknown"])

    async def test_missing_media_source_prevents_duplicate_writes(self):
        current = [video_item(source_path=None, text="PLAY.MP4")]
        get, post = self._patches(current, [], {"success": True})
        with get, post as posted:
            for action in ("plan_edit", "apply_edit", "reconcile_edit"):
                with self.subTest(action=action):
                    result = await server.dispatch({"action": action, **one_video_plan()})
                    if action == "plan_edit":
                        self.assertFalse(result["passed"], result)
                        self.assertEqual(result["added"], 0)
                        conflicts = [warning for warning in result["warnings"]
                                     if warning["code"] == "CONTENT_STATE_CONFLICT"]
                    else:
                        self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT", result)
                        conflicts = result["conflicts"]
                    self.assertEqual(conflicts[0]["reason"], "MEDIA_SOURCE_UNAVAILABLE")
                    self.assertEqual(conflicts[0]["candidate_item_ids"], ["native:clip"])
            posted.assert_not_awaited()

    async def test_apply_and_reconcile_preserve_a_later_items_saved_binding(self):
        request = one_text_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "later-caption", "frame": 20})
        bound_later = {"id": "later-caption", "item_id": "native:later", "revision": "r1"}
        record = {"idempotency_key": request["idempotency_key"],
                  "plan_hash": editplan.plan_hash(editplan.parse_plan(request)),
                  "items": [bound_later]}
        for action in ("apply_edit", "reconcile_edit"):
            with self.subTest(action=action):
                current = [{"item_id": "native:later", "revision": "r1", "type": "TextItem",
                            "text": "hello", "frame": 20, "layer": 1, "length": 10}]

                async def post(path, body=None, **unused):
                    if path == "/items/text":
                        added = {"success": True, "item_id": "native:first", "revision": "r2",
                                 **{key: body[key] for key in ("frame", "layer", "length")}}
                        current.append({**added, "type": "TextItem", "text": body["text"]})
                        return added
                    if path == "/edits/bindings":
                        return {"success": True}
                    raise AssertionError(path)

                get, patch_post = self._patches(current, [], post, [record])
                with get, patch_post as posted:
                    result = await server.dispatch({"action": action, **request})
                self.assertTrue(result["success"], result)
                self.assertEqual([(row["id"], row["op"], row["item_id"])
                                  for row in result["details"]],
                                 [("caption", "add", "native:first"),
                                  ("later-caption", "keep", "native:later")])
                self.assertEqual(sorted(item["frame"] for item in current), [0, 20])
                self.assertEqual(posted.await_args.args[1]["items"][1], bound_later)

    async def test_apply_and_reconcile_preserve_later_explicit_media_match_without_bindings(self):
        request = one_video_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "later-clip", "frame": 20})
        for action in ("plan_edit", "apply_edit", "reconcile_edit"):
            with self.subTest(action=action):
                current = [video_item("native:later", frame=20)]

                async def post(path, body=None, **unused):
                    self.assertEqual(path, "/items/video")
                    added = video_item("native:first", frame=body["frame"],
                                       layer=body["layer"], length=body["length"])
                    current.append(added)
                    return {"success": True, **added}

                get, patch_post = self._patches(current, [], post)
                with get, patch_post as posted:
                    result = await server.dispatch({"action": action, **request})
                self.assertTrue(result["success"], result)
                if action == "plan_edit":
                    self.assertTrue(result["passed"], result)
                    operations = result["ops"]
                    posted.assert_not_awaited()
                else:
                    operations = result["details"]
                    self.assertEqual(sorted(item["frame"] for item in current), [0, 20])
                    posted.assert_awaited_once()
                self.assertEqual([(row["id"], row["op"]) for row in operations],
                                 [("clip", "add"), ("later-clip", "keep")])
                self.assertEqual(operations[1]["item_id"], "native:later")

    async def test_dispatch_reserves_existing_clip_for_later_explicit_length(self):
        request = one_video_plan()
        planned = request["plan"]["scenes"][0]["items"]
        planned[0].pop("frame")
        planned.append({**planned[0], "id": "specified-length"})
        planned[0].pop("length")
        for action in ("plan_edit", "apply_edit", "reconcile_edit"):
            with self.subTest(action=action):
                current = [video_item("native:specified", frame=20)]

                async def post(path, body=None, **unused):
                    self.assertEqual(path, "/items/video")
                    self.assertEqual(body["frame"], 0)
                    added = video_item("native:added", frame=0, length=7)
                    current.append(added)
                    return {"success": True, **added}

                get, patch_post = self._patches(current, [], post)
                with get, patch_post as posted:
                    result = await server.dispatch({"action": action, **request})
                self.assertTrue(result["success"], result)
                if action == "plan_edit":
                    self.assertTrue(result["passed"], result)
                    operations = result["ops"]
                    posted.assert_not_awaited()
                else:
                    operations = result["details"]
                    posted.assert_awaited_once()
                self.assertEqual([(row["id"], row["op"]) for row in operations],
                                 [("clip", "add"), ("specified-length", "keep")])
                self.assertEqual(operations[1]["item_id"], "native:specified")

    async def test_explicit_overlay_does_not_move_sequential_frame_before_voice_end(self):
        request = {"action": "apply_edit", "plan": {"gap": 0, "scenes": [{
            "id": "scene", "items": [
                {"id": "voice", "type": "dialogue", "character": "A", "text": "line",
                 "frame": 0, "layer": 1},
                {"id": "overlay", "type": "text", "text": "overlay",
                 "frame": 0, "layer": 2, "length": 10},
                {"id": "tail", "type": "text", "text": "sequential", "layer": 1, "length": 10},
            ]}]}}
        current = []

        async def post(path, body=None, **unused):
            is_voice = path == "/items/voice"
            result = {"success": True, "item_id": f"native:{len(current)}", "revision": "r1",
                      "frame": body["frame"], "layer": body["layer"],
                      "length": 100 if is_voice else body["length"]}
            current.append({**result, "type": "VoiceItem" if is_voice else "TextItem",
                            "text": body["text"]})
            return result

        get, patch_post = self._patches(current, [{"name": "A"}], post)
        with get, patch_post:
            result = await server.dispatch(request)
        self.assertTrue(result["success"], result)
        self.assertEqual([(item["text"], item["frame"]) for item in current],
                         [("line", 0), ("overlay", 0), ("sequential", 100)])

    async def test_apply_edit_adds_then_replays(self):
        created = []
        created_items = []

        async def post(path, body=None, timeout=10.0):
            del timeout
            if path.startswith("/items/"):
                created.append((path, body))
                kind = path.rsplit("/", 1)[-1]
                result = {"success": True, "item_id": f"native:{len(created)}", "revision": "r",
                          "frame": body.get("frame", 0), "layer": body["layer"],
                          "length": 45 if kind == "voice" else body.get("length", 30)}
                created_items.append({**result, "type": {"video": "VideoItem", "voice": "VoiceItem",
                                                          "text": "TextItem"}[kind], "text": body.get("text", body.get("path", ""))})
                return result
            if path == "/edits/bindings":
                return {"success": True, "idempotency_key": body["idempotency_key"]}
            raise AssertionError(path)

        get, posted = self._patches(lambda: created_items, [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", **sample_plan()})
        self.assertTrue(result["success"])
        self.assertEqual(result["added"], 3)
        self.assertEqual([path for path, _ in created], ["/items/video", "/items/voice", "/items/text"])
        self.assertEqual(created[1][1]["character"], "ゆっくり霊夢")
        self.assertEqual([body.get("expected_timeline_id") for _, body in created],
                         [ROLLBACK_TIMELINE_ID] * 3)

        record = {
            "idempotency_key": "episode-1",
            "plan_hash": result["plan_hash"],
            "items": [{"id": row["id"], "item_id": row["item_id"], "revision": "r"} for row in result["details"]],
        }
        current = created_items

        async def get_replay(path):
            if path == "/characters":
                return {"success": True, "characters": [{"name": "ゆっくり霊夢"}]}
            if path == "/items":
                return {"success": True, "items": current}
            if path == "/edits/state":
                return {"success": True, "bindings": [record]}
            if path.startswith("/media/info?path="):
                return {"success": True, "exists": True}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get_replay)), patch.object(
                server, "ymm4_post", new_callable=AsyncMock) as replay_post:
            replayed = await server.dispatch({"action": "apply_edit", **sample_plan()})
            replay_post.assert_not_awaited()
        self.assertTrue(replayed["replayed"])
        self.assertEqual(replayed["added"], 0)
        self.assertEqual(replayed["total_frames"], result["total_frames"])
        self.assertEqual(
            [(row["frame"], row["layer"], row["length"]) for row in replayed["ops"]],
            [(row["frame"], row["layer"], row["length"]) for row in created_items],
        )

    async def test_legacy_binding_replays_and_preserves_its_digest_when_repaired(self):
        args = one_text_plan()
        # Digest produced by the pre-upgrade version for the same plan.
        previous_hash = "6433d843d81dbccf46ca40122125d4899a92b1849764bab2de2d8720614b97a7"
        expected_hash = editplan.plan_hash(editplan.parse_plan(args))
        record = {**one_text_record(), "plan_hash": previous_hash}
        old_item = {"item_id": "native:caption", "revision": "r1", "frame": 0, "layer": 1,
                    "length": 10, "type": "TextItem", "text": "hello"}
        new_item = {**old_item, "item_id": "native:replacement", "revision": "r2"}
        request = {"action": "reconcile_edit", **args, "expected_plan_hash": expected_hash}
        initial = [{"characters": []}, {"items": [old_item]}, {"bindings": [record]}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=initial)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            replay = await server.dispatch(request)
            self.assertTrue(replay["replayed"])
            self.assertEqual(replay["plan_hash"], expected_hash)
            post.assert_not_awaited()

        reads = [{"characters": []}, {"items": []}, {"bindings": [record]}, {"items": [new_item]}]
        writes = [{"success": True, **new_item},
                  {"success": True, "idempotency_key": "edit-1", "plan_hash": previous_hash,
                   "item_count": 1}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=reads)), \
             patch.object(server, "ymm4_post", AsyncMock(side_effect=writes)) as post:
            repaired = await server.dispatch(request)
            self.assertTrue(repaired["success"])
            self.assertEqual(repaired["added"], 1)
            self.assertEqual(repaired["plan_hash"], expected_hash)
            self.assertEqual([call.args[0] for call in post.await_args_list],
                             ["/items/text", "/edits/bindings"])
            self.assertEqual(post.await_args.args[1]["plan_hash"], previous_hash)
            self.assertEqual(post.await_args.args[1]["items"][0]["item_id"], "native:replacement")

        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            stale = await server.dispatch({**request, "expected_plan_hash": previous_hash})
            self.assertEqual(stale["error_code"], "PLAN_HASH_MISMATCH")
            get.assert_not_awaited()

    async def test_replay_refuses_to_report_unverified_live_timing(self):
        request = {"action": "reconcile_edit", **one_text_plan()}
        item = {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                "frame": 0, "layer": 1, "length": 10, "text": "hello"}
        for invalid in ({"length": None}, {"frame": False}, {"layer": 1.0},
                        {"frame": 2_147_483_647}):
            with self.subTest(invalid=invalid), \
                 patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                     {"characters": []}, {"items": [{**item, **invalid}]},
                     {"bindings": [one_text_record()]}])), \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                replay = await server.dispatch(request)
                self.assertIs(replay["success"], False)
                self.assertEqual(replay["error_code"], "EDIT_VERIFY_FAILED")
                self.assertEqual(replay["item_id"], item["item_id"])
                post.assert_not_awaited()

    async def test_invalid_plan_never_touches_http(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get, patch.object(
                server, "ymm4_post", new_callable=AsyncMock) as post:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "plan_edit", "plan": {"scenes": []}})
            get.assert_not_awaited()
            post.assert_not_awaited()

    async def test_checked_replay_requires_matching_project_settings(self):
        args = {**one_text_plan(), "check_project_settings": True}
        args["plan"]["project"] = {"fps": 30, "width": 1280, "height": 720}
        parsed = editplan.parse_plan(args)
        project = parsed["project"]
        record = {**one_text_record(), "plan_hash": editplan.plan_hash(parsed)}
        confirmed = {"success": True, **project}
        current = {"success": True, "items": [
            {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
             "frame": 0, "layer": 1, "length": 10, "text": "hello"}]}
        replies = (
            ({**confirmed, "fps": project["fps"] + 1}, False),
            ({key: value for key, value in confirmed.items() if key != "height"}, False),
            ({**confirmed, "error_code": "UNAVAILABLE"}, False),
            ({**confirmed, "outcome_unknown": True}, False),
            (ValueError("unreadable project response"), False),
            (confirmed, True),
        )
        for reply, matches in replies:
            with self.subTest(reply=reply):
                with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                        {"success": True, "characters": []}, current,
                        {"success": True, "bindings": [record]}, reply])) as get, \
                     patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                    result = await server.dispatch({"action": "apply_edit", **args})
                    post.assert_not_awaited()
                    self.assertEqual(get.await_args.args, ("/project",))
                    self.assertEqual(get.await_count, 4)
                self.assertIs(result["success"], matches)
                if matches:
                    self.assertTrue(result["replayed"])
                    self.assertEqual(result["added"], 0)
                else:
                    self.assertEqual(result["error_code"], "PROJECT_SETTINGS_MISMATCH")

    async def test_checked_replay_requires_the_same_live_timeline(self):
        args = {**one_text_plan(), "check_project_settings": True}
        timeline = "timeline:" + "a" * 32
        project = editplan.parse_plan(args)["project"]
        current = {"timeline_id": timeline, "count": 1, "items": [
            {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
             "frame": 0, "layer": 1, "length": 10, "text": "hello"},
        ]}
        for expected, matches in ((timeline, True), ("timeline:" + "b" * 32, False)):
            with (self.subTest(expected=expected),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": []}, current, {"bindings": [one_text_record()]},
                      {"success": True, **project, "timeline_id": expected},
                  ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({"action": "reconcile_edit", **args})
                self.assertIs(result["success"], matches, result)
                if matches:
                    self.assertTrue(result["replayed"])
                else:
                    self.assertEqual(result["error_code"], "PROJECT_TIMELINE_MISMATCH")
                post.assert_not_awaited()

    async def test_missing_host_source_is_reported_before_any_mutation(self):
        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": [{"name": "ゆっくり霊夢"}]}
            if path == "/items":
                return {"success": True, "items": []}
            if path == "/edits/state":
                return {"success": True, "bindings": []}
            if path.startswith("/media/info?path="):
                return {"success": True, "exists": False}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            preview = await server.dispatch({"action": "plan_edit", **sample_plan()})
            self.assertFalse(preview["passed"])
            self.assertTrue(any(w["code"] == "SOURCE_MISSING" for w in preview["warnings"]))
            applied = await server.dispatch({"action": "apply_edit", **sample_plan()})
            self.assertEqual(applied["error_code"], "SOURCE_MISSING")
            post.assert_not_awaited()

    async def test_unverified_media_receipt_stops_before_adding(self):
        for receipt in (
            {"success": True, "exists": True, "path": "C:/Videos/other.mp4"},
            {"success": True, "exists": False, "path": "C:/Videos/other.mp4"},
            {"success": True, "exists": True, "path": None},
            {"success": True, "exists": True, "error_code": "MEDIA_INFO_UNAVAILABLE"},
            {"success": True, "exists": True, "outcome_unknown": True},
            ValueError("Malformed media response"),
        ):
            with self.subTest(receipt=receipt), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": []}, {"items": []}, receipt,
            ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({"action": "apply_edit", **one_video_plan()})
                self.assertEqual(result["error_code"], "SOURCE_CHECK_UNAVAILABLE")
                post.assert_not_awaited()

    async def test_wrong_add_placement_stops_before_more_edits_or_bindings(self):
        args = one_text_plan()
        args["plan"]["scenes"][0]["items"].append({
            "id": "next", "type": "text", "text": "next", "frame": 20, "layer": 1, "length": 10})
        planned = {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                   "frame": 0, "layer": 1, "length": 10, "text": "hello"}
        for field, unexpected in (("frame", 5), ("layer", 2), ("length", 12),
                                  ("verified", False), ("layer", None),
                                  ("endFrame", 11), ("end_frame", 10.0)):
            with self.subTest(field=field):
                changed = {**planned, field: unexpected}
                if unexpected is None:
                    del changed[field]
                    changed["verified"] = True
                following = {**planned, "item_id": "native:next", "frame": 20, "text": "next"}
                current = []

                async def reply(path, body, **kwargs):
                    if path == "/items/text":
                        current.append(changed if not current else following)
                        return {"success": True, **current[-1]}
                    return {"success": True}

                get, post = self._patches(current, [], reply)
                with get, post as posted:
                    result = await server.dispatch({"action": "apply_edit", **args})
                self.assertEqual(result["error_code"], "EDIT_ADD_PLACEMENT_UNVERIFIED")
                self.assertEqual(result["placement"]["fields"], [field])
                self.assertEqual(result["details"][0]["item_id"], "native:caption")
                self.assertTrue(result["outcome_unknown"])
                posted.assert_awaited_once()
                path, payload = posted.await_args.args
                self.assertEqual(path, "/items/text")
                self.assertEqual({key: payload[key] for key in ("frame", "layer", "length", "text")},
                                 {"frame": 0, "layer": 1, "length": 10, "text": "hello"})

    async def test_text_readback_must_match_plan_before_saving_a_binding(self):
        args = one_text_plan("first\nsecond")
        native = {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                  "frame": 0, "layer": 1, "length": 10}
        for changed, field in (({"text": "wrong line"}, "text"), ({}, "text"),
                               ({"text": "first\nsecond", "type": "VoiceItem"}, "type"),
                               ({"text": "first\r\nsecond"}, None)):
            with self.subTest(changed=changed):
                items = []

                async def post(path, body, **options):
                    if path == "/items/text":
                        items.append({**native, **changed})
                        return {"success": True, **native, "text": body["text"]}
                    self.assertEqual(path, "/edits/bindings")
                    return {"success": True}

                get, post_mock = self._patches(items, [], post)
                with get, post_mock as posted:
                    result = await server.dispatch({"action": "apply_edit", **args})
                if field is None:
                    self.assertTrue(result["success"], result)
                    self.assertEqual(posted.await_count, 2)
                else:
                    self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
                    self.assertEqual(result["verification_failures"][0]["fields"], [field])
                    posted.assert_awaited_once()

    async def test_reconcile_rejects_a_saved_binding_with_different_text(self):
        args = one_text_plan()
        item = {"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                "frame": 0, "layer": 1, "length": 10, "text": "wrong line"}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": []}, {"items": [item]}, {"bindings": [one_text_record()]}])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({"action": "reconcile_edit", **args})
        self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
        self.assertEqual(result["conflicts"][0]["fields"], ["text"])
        post.assert_not_awaited()

    async def test_wrong_voice_receipt_stops_before_adding_the_following_subtitle(self):
        request = sample_plan(scenes=[{"id": "scene", "items": [
            {"id": "voice", "type": "dialogue", "character": "ゆっくり霊夢", "text": "こんにちは", "layer": 1},
            {"id": "caption", "type": "subtitle", "text": "こんにちは", "length": 10, "layer": 2},
        ]}])
        receipt = {"success": True, "verified": True, "item_id": "native:voice", "revision": "r1",
                   "type": "VoiceItem", "text": "こんにちは", "frame": 0, "layer": 1, "length": 20}
        for changes, fields in (
            ({"text": "別のセリフ"}, ["text"]),
            ({"character": "ゆっくり魔理沙", "verified": False}, ["verified", "character"]),
            ({"character": None, "verified": False}, ["verified", "character"]),
        ):
            with self.subTest(changes=changes):
                get, post = self._patches([], [{"name": "ゆっくり霊夢"}], {**receipt, **changes})
                with get, post as posted:
                    result = await server.dispatch({"action": "apply_edit", **request})
                self.assertEqual(result["error_code"], "EDIT_ADD_CONTENT_UNVERIFIED")
                self.assertEqual(result["content"]["fields"], fields)
                if "character" in changes:
                    self.assertEqual(result["content"]["requested"]["character"], "ゆっくり霊夢")
                    self.assertEqual(result["content"]["observed"]["character"], changes["character"])
                posted.assert_awaited_once()
                self.assertEqual(posted.await_args.args[0], "/items/voice")

    async def test_media_receipt_accepts_the_same_windows_path(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
            {"characters": []}, {"items": []},
            {"success": True, "exists": True, "path": r"c:\VIDEOS\PLAY.MP4"},
        ])):
            result = await server.dispatch({"action": "plan_edit", **one_video_plan()})
        self.assertTrue(result["passed"])
        self.assertEqual(result["warnings"], [])

    async def test_unknown_character_is_rejected_before_add(self):
        get, post = self._patches([], [{"name": "ゆっくり魔理沙"}], {"success": True})
        with get, post as posted:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "apply_edit", **sample_plan()})
            posted.assert_not_awaited()

    async def test_apply_does_not_write_when_host_cannot_identify_timeline(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
            {"characters": []}, {"items": [], "count": 0, "timeline_id": None},
        ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
        post.assert_not_awaited()
        self.assertEqual(result["error_code"], "TIMELINE_UNAVAILABLE")

    async def test_initial_edit_inventory_must_be_complete_before_any_write(self):
        for snapshot, code in (
            ({"items": [], "count": 1}, "ITEMS_SNAPSHOT_INVALID"),
            ({"items": [], "timeline_id": ROLLBACK_TIMELINE_ID}, "ITEMS_SNAPSHOT_INVALID"),
            ({"items": [], "count": 0, "error_code": "ITEMS_UNAVAILABLE"}, "ITEMS_UNAVAILABLE"),
            ({"items": [], "count": 0, "success": 1}, "ITEMS_UNAVAILABLE"),
            ({"items": [], "count": 0, "success": True, "outcome_unknown": True}, "ITEMS_UNAVAILABLE"),
        ):
            with self.subTest(snapshot=snapshot), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=[{"characters": []}, snapshot])), \
                    patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            post.assert_not_awaited()
            self.assertEqual(result["error_code"], code)

    async def test_incomplete_edit_readback_does_not_save_bindings(self):
        item = {"item_id": "native:caption", "revision": "r1", "frame": 0,
                "layer": 1, "length": 10, "type": "TextItem", "text": "hello"}
        initial = {"items": [], "count": 0, "timeline_id": ROLLBACK_TIMELINE_ID}
        for extra, code in (({"count": 2}, "ITEMS_SNAPSHOT_INVALID"),
                            ({"count": 1, "error_code": "ITEMS_UNAVAILABLE"}, "ITEMS_UNAVAILABLE")):
            snapshot = {"items": [item], "timeline_id": ROLLBACK_TIMELINE_ID, **extra}
            get = AsyncMock(side_effect=[{"characters": []}, initial, {"bindings": []}, snapshot])
            post = AsyncMock(return_value={"success": True, **item})
            with self.subTest(snapshot=snapshot), patch.object(server, "ymm4_get", get), \
                    patch.object(server, "ymm4_post", post):
                result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            self.assertEqual([entry.args[0] for entry in post.await_args_list], ["/items/text"])
            self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
            self.assertEqual(result["verification"]["error_code"], code)
            self.assertTrue(result["outcome_unknown"])

    async def test_readback_from_a_different_timeline_does_not_save_bindings(self):
        item = {"item_id": "native:caption", "revision": "r1", "frame": 0,
                "layer": 1, "length": 10, "type": "TextItem", "text": "hello"}
        get = AsyncMock(side_effect=[
            {"characters": []}, {"items": [], "count": 0, "timeline_id": ROLLBACK_TIMELINE_ID},
            {"bindings": []}, {"items": [item], "count": 1, "timeline_id": "timeline:" + "b" * 32},
        ])
        with patch.object(server, "ymm4_get", get), patch.object(
                server, "ymm4_post", AsyncMock(return_value={"success": True, **item})) as post:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
        self.assertEqual([entry.args[0] for entry in post.await_args_list], ["/items/text"])
        self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
        self.assertTrue(result["outcome_unknown"])

    async def test_partial_failure_rolls_back_the_failed_scene(self):
        calls = []

        async def post(path, body=None, timeout=10.0):
            del timeout
            calls.append((path, body))
            if path == "/items/video":
                return {"success": True, "item_id": "native:bg", "revision": "r", "frame": 0, "length": 300}
            if path == "/items/voice":
                return {"success": False, "error": "character missing"}
            if path == "/items/rollback":
                return {"success": True, "removed": 1, "item_ids": body["item_ids"]}
            raise AssertionError(path)

        get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", **sample_plan()})
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "EDIT_PARTIAL_FAILURE")
        self.assertTrue(result["rolled_back"])
        self.assertEqual(result["added"], 0)
        self.assertEqual(result["failed_scene"], "intro")
        self.assertEqual(result["committed_scenes"], [])
        self.assertEqual(calls[-1], ("/items/rollback", {"item_ids": ["native:bg"],
                                                       "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                                       "expected_revisions": {"native:bg": "r"}}))

    async def test_unknown_add_outcome_does_not_delete(self):
        calls = []

        async def post(path, body=None, timeout=10.0):
            del timeout, body
            calls.append(path)
            if path == "/items/video":
                raise httpx.ConnectError("connection lost")
            raise AssertionError(path)

        get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", **sample_plan()})
        self.assertEqual(result["error_code"], "EDIT_REQUEST_FAILED")
        self.assertTrue(result["outcome_unknown"])
        self.assertFalse(result["rolled_back"])
        self.assertNotIn("/items/rollback", calls)

    async def test_unverified_add_id_stops_editing_without_deleting_or_saving(self):
        args = {"plan": {"scenes": [{"id": "intro", "items": [
            {"id": "a", "type": "text", "text": "a", "length": 10},
            {"id": "b", "type": "text", "text": "b", "length": 10},
            {"id": "c", "type": "text", "text": "c", "length": 10},
        ]}]}, "idempotency_key": "unverified-add-id"}
        existing = {"item_id": "native:existing", "revision": "r2", "frame": 90,
                    "layer": 2, "length": 10, "type": "TextItem", "text": "original"}
        a = {"success": True, "item_id": "native:a", "revision": "r1", "frame": 0,
             "layer": 0, "length": 10}
        for invalid_id, issue in (
            ({}, {"error_code": "ITEM_ID_INVALID"}),
            ({"item_id": None}, {"error_code": "ITEM_ID_INVALID"}),
            ({"item_id": " "}, {"error_code": "ITEM_ID_INVALID"}),
            ({"item_id": "native:bad\n"}, {"error_code": "ITEM_ID_INVALID"}),
            ({"item_id": "\ud800"}, {"error_code": "ITEM_ID_INVALID"}),
            ({"item_id": "native:existing"}, {"error_code": "ITEM_ID_REUSED", "item_id": "native:existing"}),
            ({"item_id": "native:a"}, {"error_code": "ITEM_ID_REUSED", "item_id": "native:a"}),
        ):
            with self.subTest(invalid_id=invalid_id):
                b = {"success": True, "revision": "r1", "frame": 10, "layer": 0, "length": 10,
                     **invalid_id}
                snapshots = iter(([existing], []))
                get, posted = self._patches(lambda: next(snapshots), [], [
                    a, b, {"success": False}, {"success": True}, {"success": True},
                ])
                with get, posted as post:
                    result = await server.dispatch({"action": "apply_edit", **args})
                self.assertEqual([entry.args[0] for entry in post.await_args_list],
                                 ["/items/text", "/items/text"])
                self.assertEqual(result["error_code"], "EDIT_ADD_ID_UNVERIFIED")
                self.assertEqual(result["failed_id"], "b")
                self.assertEqual(result["verification"], issue)
                self.assertNotIn("failure", result)
                self.assertTrue(result["outcome_unknown"])
                self.assertFalse(result["rolled_back"])
                self.assertEqual(result["added"], 1)
                self.assertEqual([item["item_id"] for item in result["details"]], ["native:a"])

    async def test_failed_scene_requires_readback_after_delete(self):
        args = {"plan": {"scenes": [{"id": "intro", "items": [
            {"id": "a", "type": "text", "text": "a", "length": 10},
            {"id": "b", "type": "text", "text": "b", "length": 10},
            {"id": "c", "type": "text", "text": "c", "length": 10},
        ]}]}, "idempotency_key": "rollback-readback"}
        a = {"item_id": "native:a", "revision": "r1", "frame": 0, "length": 10}
        b = {"item_id": "native:b", "revision": "r1", "frame": 10, "length": 10}
        for readback, expected_added, expected_ids, unknown in (
            ({"items": [b], "count": 1, "timeline_id": ROLLBACK_TIMELINE_ID}, 1, ["native:b"], False),
            ({"items": [], "count": 1, "timeline_id": ROLLBACK_TIMELINE_ID}, 2, [], True),
            ({"items": [], "count": 0, "timeline_id": "timeline:" + "b" * 32}, 2, [], True),
            ({"items": [], "count": 0}, 2, [], True),
            ({"success": False, "error_code": "ITEMS_UNAVAILABLE"}, 2, [], True),
            ({"items": [], "count": 0, "error_code": "ITEMS_UNAVAILABLE"}, 2, [], True),
            ({"success": True, "items": [], "count": 0, "timeline_id": ROLLBACK_TIMELINE_ID,
              "outcome_unknown": True}, 2, [], True),
            (httpx.ConnectError("readback disconnected"), 2, [], True),
        ):
            with self.subTest(readback=readback):
                get = AsyncMock(side_effect=[
                    {"characters": []}, {"items": [], "count": 0, "timeline_id": ROLLBACK_TIMELINE_ID},
                    {"bindings": []}, readback,
                ])
                post = AsyncMock(side_effect=[
                    {"success": True, **a}, {"success": True, **b}, {"success": False},
                    {"success": True, "removed": 2, "item_ids": ["native:a", "native:b"]},
                    {"success": True},
                ])
                with patch.object(server, "ymm4_get", get), patch.object(server, "ymm4_post", post):
                    result = await server.dispatch({"action": "apply_edit", **args})
                self.assertFalse(result["rolled_back"])
                self.assertEqual(result["added"], expected_added)
                self.assertEqual(result.get("outcome_unknown", False), unknown)
                self.assertEqual(result["rollback"]["error_code"], "ROLLBACK_VERIFY_FAILED")
                self.assertIn(call("/items/rollback", {"item_ids": ["native:a", "native:b"],
                                                     "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                                     "expected_revisions": {"native:a": "r1", "native:b": "r1"}}),
                              post.await_args_list)
                binding_posts = [call.args[1] for call in post.await_args_list
                                 if call.args[0] == "/edits/bindings"]
                self.assertEqual([item["item_id"] for body in binding_posts
                                  for item in body["items"]], expected_ids)

    async def test_uncertain_add_after_prior_success_keeps_scene_for_inspection(self):
        unconfirmed = {"success": True, "item_id": "native:voice", "revision": "r2",
                       "frame": 0, "layer": 7, "length": 10}
        for failure, expected_code, saves_bindings in (
            ({"success": False, "error_code": "ADD_OUTCOME_UNKNOWN", "outcome_unknown": True},
             "EDIT_PARTIAL_FAILURE", True),
            ({"success": False, "error_code": "TIMELINE_CHANGED", "outcome_unknown": True},
             "EDIT_PARTIAL_FAILURE", False),
            (None, "EDIT_PARTIAL_FAILURE", True),
            (ValueError("invalid JSON"), "EDIT_REQUEST_FAILED", True),
            ({**unconfirmed, "outcome_unknown": True}, "EDIT_PARTIAL_FAILURE", True),
            ({**unconfirmed, "error_code": "TIMELINE_CHANGED"}, "EDIT_PARTIAL_FAILURE", False),
        ):
            with self.subTest(failure=failure):
                async def post(path, body=None, timeout=10.0):
                    if path == "/items/video":
                        return {"success": True, "item_id": "native:bg", "revision": "r1",
                                "frame": 0, "length": 300}
                    if path == "/items/voice":
                        if isinstance(failure, Exception):
                            raise failure
                        return failure
                    return {"success": True}

                get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], post)
                with get, posted as mock_post:
                    result = await server.dispatch({"action": "apply_edit", **sample_plan()})
                self.assertEqual(result["error_code"], expected_code)
                self.assertTrue(result["outcome_unknown"])
                self.assertFalse(result["rolled_back"])
                self.assertEqual(result["added"], 1)
                self.assertEqual(result["details"][0]["item_id"], "native:bg")
                calls = ["/items/video", "/items/voice"]
                if saves_bindings:
                    calls.append("/edits/bindings")
                else:
                    self.assertEqual(result["binding_error"]["error_code"], "TIMELINE_CHANGED")
                self.assertEqual([entry.args[0] for entry in mock_post.await_args_list], calls)

    async def test_rollback_skips_delete_without_original_timeline(self):
        with patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server._delete_item_ids(["native:a"], None, expected_revisions={"native:a": "r1"})
        post.assert_not_awaited()
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(result["verification"]["error_code"], "ROLLBACK_TIMELINE_UNAVAILABLE")

    async def test_rollback_requires_a_revision_for_every_target(self):
        for revisions in ({}, {"native:a": " "}, {"native:a": "r1", "unexpected": "r2"}):
            with self.subTest(revisions=revisions), patch.object(
                    server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server._delete_item_ids(
                    ["native:a"], ROLLBACK_TIMELINE_ID, expected_revisions=revisions)
            post.assert_not_awaited()
            self.assertEqual(result["verification"]["error_code"], "ROLLBACK_REVISION_UNAVAILABLE")

    async def test_rollback_stops_when_delete_reports_a_timeline_switch(self):
        refused = {"success": False, "error_code": "ROLLBACK_TIMELINE_CHANGED"}
        with patch.object(server, "ymm4_post", AsyncMock(return_value=refused)), \
             patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            result = await server._delete_item_ids(
                ["native:a"], ROLLBACK_TIMELINE_ID, expected_revisions={"native:a": "r1"})
        get.assert_not_awaited()
        self.assertTrue(result["outcome_unknown"])
        self.assertEqual(result["verification"], refused)

    async def test_failed_scene_preserves_an_item_edited_before_rollback(self):
        added = {"success": True, "item_id": "native:bg", "revision": "r1",
                 "frame": 0, "length": 300}
        refused = {"success": False, "error_code": "REVISION_CONFLICT"}

        async def post(path, body, **kwargs):
            if path == "/items/video":
                return added
            if path == "/items/voice":
                return {"success": False, "error": "add failed"}
            if path == "/items/rollback":
                self.assertEqual(body, {"item_ids": ["native:bg"],
                                        "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                        "expected_revisions": {"native:bg": "r1"}})
                return refused
            self.fail(f"unexpected write {path}")

        get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", **sample_plan()})
        self.assertFalse(result["rolled_back"])
        self.assertEqual(result["added"], 1)
        self.assertEqual(result["details"][0]["item_id"], "native:bg")
        self.assertEqual(result["rollback"]["verification"], refused)

    async def test_rollback_rejects_contradictory_success_receipts(self):
        for marker in ({"error_code": "DELETE_FAILED"}, {"outcome_unknown": True}):
            with self.subTest(marker=marker):
                receipt = {"success": True, "removed": 1, **marker}
                snapshot = {"count": 0, "items": [], "timeline_id": ROLLBACK_TIMELINE_ID}
                with patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post, \
                     patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)) as get:
                    result = await server._delete_item_ids(
                        ["native:a"], ROLLBACK_TIMELINE_ID, expected_revisions={"native:a": "r1"})
                self.assertFalse(result["success"])
                self.assertTrue(result["outcome_unknown"])
                self.assertEqual(result["verification"]["error_code"], "ROLLBACK_RECEIPT_INVALID")
                post.assert_awaited_once()
                get.assert_not_awaited()

    async def test_failed_scene_saves_bindings_only_if_delete_failure_is_known(self):
        for unknown in (True, False):
            with self.subTest(unknown=unknown):
                added = {"success": True, "item_id": "native:bg", "revision": "r1",
                         "frame": 0, "length": 300}
                refusal = {"success": False, "error": "delete failed", "outcome_unknown": unknown}
                get, posted = self._patches([], [{"name": "ゆっくり霊夢"}],
                                            [added, {"success": False}, refusal, {"success": True}])
                with get, posted as post:
                    result = await server.dispatch({"action": "apply_edit", **sample_plan()})
                self.assertFalse(result["rolled_back"])
                self.assertEqual(result.get("outcome_unknown", False), unknown)
                self.assertEqual(result["rollback"]["failure"], refusal)
                self.assertIn(call("/items/rollback", {"item_ids": ["native:bg"],
                                                     "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                                     "expected_revisions": {"native:bg": "r1"}}),
                              post.await_args_list)
                binding_posts = [entry.args[1] for entry in post.await_args_list
                                 if entry.args[0] == "/edits/bindings"]
                binding_ids = [item["item_id"] for body in binding_posts for item in body["items"]]
                self.assertEqual(binding_ids, [] if unknown else ["native:bg"])

    async def test_atomic_scenes_false_keeps_partial_adds(self):
        async def post(path, body=None, timeout=10.0):
            del timeout
            if path == "/items/video":
                return {"success": True, "item_id": "native:bg", "revision": "r", "frame": 0, "length": 300}
            if path == "/items/voice":
                return {"success": False, "error": "character missing"}
            if path == "/edits/bindings":
                return {"success": True, "idempotency_key": body["idempotency_key"]}
            raise AssertionError(path)

        get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", "atomic_scenes": False, **sample_plan()})
        self.assertFalse(result["success"])
        self.assertFalse(result["rolled_back"])
        self.assertEqual(result["added"], 1)
        self.assertEqual(result["details"][0]["item_id"], "native:bg")

    async def test_failed_scene_rolls_back_only_that_scene(self):
        calls = []

        async def post(path, body=None, timeout=10.0):
            del timeout
            calls.append((path, body))
            if path == "/items/text":
                text = body["text"]
                if text == "keep-me":
                    return {"success": True, "item_id": "native:intro", "revision": "r", "frame": 0, "length": 10}
                if text == "temp":
                    return {"success": True, "item_id": "native:body", "revision": "r", "frame": 20, "length": 10}
                return {"success": False, "error": "boom"}
            if path == "/edits/bindings":
                return {"success": True, "idempotency_key": body["idempotency_key"]}
            if path == "/items/rollback":
                return {"success": True, "removed": 1, "item_ids": body["item_ids"]}
            raise AssertionError(path)

        plan = {"plan": {"scenes": [
            {"id": "intro", "items": [{"id": "t1", "type": "text", "text": "keep-me", "length": 10, "layer": 1}]},
            {"id": "body", "items": [
                {"id": "t2", "type": "text", "text": "temp", "length": 10, "layer": 1, "frame": 20},
                {"id": "t3", "type": "text", "text": "fail", "length": 10, "layer": 1, "frame": 40},
            ]},
        ]}, "idempotency_key": "ep-2"}
        snapshots = iter(([], [{"item_id": "native:intro", "revision": "r",
                                "frame": 0, "layer": 1, "length": 10, "type": "TextItem"}]))
        get, posted = self._patches(lambda: next(snapshots), [{"name": "ゆっくり霊夢"}], post)
        with get, posted:
            result = await server.dispatch({"action": "apply_edit", **plan})
        self.assertFalse(result["success"])
        self.assertTrue(result["rolled_back"])
        self.assertEqual(result["committed_scenes"], ["intro"])
        self.assertEqual(result["failed_scene"], "body")
        self.assertEqual(result["added"], 1)
        self.assertEqual(result["details"][0]["item_id"], "native:intro")
        deletes = [body for path, body in calls if path == "/items/rollback"]
        self.assertEqual(deletes, [{"item_ids": ["native:body"],
                                   "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                   "expected_revisions": {"native:body": "r"}}])
        bindings = [body for path, body in calls if path == "/edits/bindings"]
        self.assertEqual(bindings[0]["items"][0]["item_id"], "native:intro")

    async def test_unconfirmed_live_timeline_after_rollback_blocks_binding_save(self):
        intro = {"item_id": "native:intro", "revision": "r1", "frame": 0,
                 "layer": 1, "length": 10, "type": "TextItem", "text": "keep"}
        body = {**intro, "item_id": "native:body", "frame": 20, "text": "temp"}
        plan = {"plan": {"scenes": [
            {"id": "intro", "items": [
                {"id": "keep", "type": "text", "text": "keep", "layer": 1, "length": 10}]},
            {"id": "body", "items": [
                {"id": "temp", "type": "text", "text": "temp", "layer": 1, "frame": 20, "length": 10},
                {"id": "fail", "type": "text", "text": "fail", "layer": 1, "frame": 40, "length": 10}]},
        ]}, "idempotency_key": "verify-partial-save"}
        posts = [{**intro, "success": True}, {**body, "success": True},
                 {"success": False, "error": "add failed"},
                 {"success": True, "removed": 1, "item_ids": ["native:body"]},
                 {"success": True}]
        for readback, verification_error in (
            ({"items": [intro], "count": 1}, "ROLLBACK_TIMELINE_UNAVAILABLE"),
            ({"items": [], "count": 1, "timeline_id": "timeline:" + "b" * 32},
             "ITEMS_SNAPSHOT_INVALID"),
            (httpx.ConnectError("rollback readback disconnected"), "ITEMS_UNAVAILABLE"),
        ):
            gets = [{"characters": []}, {"items": [], "count": 0, "timeline_id": ROLLBACK_TIMELINE_ID},
                    {"bindings": []}, readback]
            with (
                self.subTest(readback=readback),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)) as post,
            ):
                result = await server.dispatch({"action": "apply_edit", **plan})
                self.assertEqual([entry.args[0] for entry in post.await_args_list],
                                 ["/items/text", "/items/text", "/items/text", "/items/rollback"])
                self.assertTrue(result["outcome_unknown"])
                self.assertFalse(result["rolled_back"])
                self.assertEqual(result["committed_scenes"], ["intro"])
                self.assertEqual(result["binding_error"]["error_code"], "TIMELINE_UNAVAILABLE")
                self.assertEqual(result["rollback"]["verification"]["error_code"], verification_error)

    async def test_scene_rollback_checks_original_and_committed_items(self):
        intro = {"item_id": "native:intro", "revision": "r1", "frame": 0,
                 "layer": 1, "length": 10, "type": "TextItem", "text": "keep"}
        original = {**intro, "item_id": "native:original", "frame": 90, "text": "original"}
        temporary = {**intro, "item_id": "native:temporary", "frame": 20, "text": "temp"}
        plan = {"plan": {"scenes": [
            {"id": "intro", "items": [
                {"id": "keep", "type": "text", "text": "keep", "layer": 1, "length": 10}]},
            {"id": "body", "items": [
                {"id": "temp", "type": "text", "text": "temp", "layer": 1, "frame": 20, "length": 10},
                {"id": "fail", "type": "text", "text": "fail", "layer": 1, "frame": 40, "length": 10}]},
        ]}, "idempotency_key": "rollback-retains-items"}
        for remaining, verification in (
            ([original], {"error_code": "ROLLBACK_RETAINED_ITEMS_MISSING",
                          "missing_item_ids": ["native:intro"]}),
            ([intro], {"error_code": "ROLLBACK_RETAINED_ITEMS_MISSING",
                       "missing_item_ids": ["native:original"]}),
            ([{**original, "frame": 120, "revision": "r2"}, intro],
             {"error_code": "ROLLBACK_RETAINED_ITEMS_CHANGED", "changed_item_ids": ["native:original"]}),
            ([original, {**intro, "text": "changed", "revision": "r3"}],
             {"error_code": "ROLLBACK_RETAINED_ITEMS_CHANGED", "changed_item_ids": ["native:intro"]}),
            ([original, {key: value for key, value in intro.items() if key != "revision"}],
             {"error_code": "ROLLBACK_RETAINED_ITEMS_CHANGED", "changed_item_ids": ["native:intro"]}),
            ([original, intro], None),
        ):
            with self.subTest(verification=verification):
                gets = [{"characters": []},
                        {"items": [original], "count": 1, "timeline_id": ROLLBACK_TIMELINE_ID},
                        {"bindings": []},
                        {"items": remaining, "count": len(remaining), "timeline_id": ROLLBACK_TIMELINE_ID}]
                posts = [{**intro, "success": True}, {**temporary, "success": True},
                         {"success": False, "error": "add failed"},
                         {"success": True, "removed": 1, "item_ids": ["native:temporary"]},
                         {"success": True}]
                with patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)), \
                     patch.object(server, "ymm4_post", AsyncMock(side_effect=posts)) as post:
                    result = await server.dispatch({"action": "apply_edit", **plan})

                self.assertEqual(result["rolled_back"], verification is None, result)
                self.assertEqual(result["added"], 1, result)
                saved = any(entry.args[0] == "/edits/bindings" for entry in post.await_args_list)
                self.assertEqual(saved, verification is None)
                if verification is not None:
                    self.assertTrue(result["outcome_unknown"])
                    self.assertEqual(result["binding_error"]["error_code"], verification["error_code"])
                    self.assertEqual(result["rollback"]["verification"], verification)

    async def test_explicit_final_scene_rolls_back_an_overlong_native_voice(self):
        plan = {"plan": {"scenes": [
            {"id": "intro", "items": [
                {"id": "title", "type": "text", "text": "Title", "length": 10, "layer": 1},
            ]},
            {"id": "end", "duration_policy": "explicit", "duration": 45, "items": [
                {"id": "line", "type": "voice", "text": "hi", "character": "A", "layer": 2},
            ]},
        ]}}
        title = {"item_id": "native:title", "revision": "r1", "frame": 0, "length": 10,
                 "layer": 1, "type": "TextItem", "text": "Title"}
        voice = {"item_id": "native:line", "revision": "r2", "frame": 10, "length": 70,
                 "layer": 2, "type": "VoiceItem", "text": "hi", "character": "A"}
        current = []

        async def post(path, body, **unused):
            if path == "/items/rollback":
                self.assertEqual(body, {"item_ids": ["native:line"],
                                        "expected_timeline_id": ROLLBACK_TIMELINE_ID,
                                        "expected_revisions": {"native:line": "r2"}})
                current.remove(voice)
                return {"success": True, "removed": 1, "item_ids": ["native:line"]}
            item = {"/items/text": title, "/items/voice": voice}[path]
            current.append(item)
            return {"success": True, **item}

        get, post_mock = self._patches(current, [{"name": "A"}], post)
        with get, post_mock as posted:
            result = await server.dispatch({"action": "apply_edit", **plan})
        self.assertEqual(result.get("error_code"), "SCENE_DURATION_EXCEEDED", result)
        self.assertEqual(result["failed_id"], "line")
        self.assertEqual((result["scene_end_frame"], result["actual_end_frame"]), (55, 80))
        self.assertEqual(result["committed_scenes"], ["intro"])
        self.assertEqual(result["added"], 1)
        self.assertTrue(result["rolled_back"])
        self.assertEqual(current, [title])
        self.assertEqual([call.args[0] for call in posted.await_args_list],
                         ["/items/text", "/items/voice", "/items/rollback"])

    async def test_explicit_scene_stops_before_adding_later_items_after_an_overrun(self):
        plan = {"plan": {"scenes": [
            {"id": "scene", "duration_policy": "explicit", "duration": 45, "items": [
                {"id": "line", "type": "voice", "text": "hi", "character": "A", "layer": 2},
                {"id": "caption", "type": "text", "text": "next", "length": 4, "layer": 3},
            ]},
        ]}}
        voice = {"item_id": "native:line", "revision": "r1", "frame": 0, "length": 60,
                 "layer": 2, "type": "VoiceItem", "text": "hi", "character": "A"}
        for atomic in (True, False):
            current = []

            async def post(path, body, **unused):
                if path == "/items/voice":
                    current.append(voice)
                    return {"success": True, **voice}
                if path == "/items/rollback":
                    self.assertEqual(body["item_ids"], [voice["item_id"]])
                    current.remove(voice)
                    return {"success": True, "removed": 1, "item_ids": [voice["item_id"]]}
                self.fail(f"Unexpected additional write: {path}")

            with self.subTest(atomic=atomic):
                get, post_mock = self._patches(current, [{"name": "A"}], post)
                with get, post_mock as posted:
                    result = await server.dispatch({"action": "apply_edit", **plan, "atomic_scenes": atomic})
                self.assertEqual(result.get("error_code"), "SCENE_DURATION_EXCEEDED", result)
                self.assertEqual(result["failed_id"], "line")
                self.assertEqual(result["failed_index"], 0)
                self.assertEqual(result["rolled_back"], atomic)
                self.assertEqual(current, [] if atomic else [voice])
                expected_paths = ["/items/voice", "/items/rollback"] if atomic else ["/items/voice"]
                self.assertEqual([call.args[0] for call in posted.await_args_list], expected_paths)

    async def test_explicit_scene_checks_reused_and_bound_voice_duration(self):
        args = {"plan": {"gap": 3, "scenes": [
            {"id": "end", "duration_policy": "explicit", "duration": 45, "items": [
                {"id": "line", "type": "voice", "text": "hi", "character": "A", "layer": 2},
            ]},
        ]}, "idempotency_key": "reviewed-final-scene"}
        voice = {"item_id": "native:line", "revision": "r2", "frame": 0, "length": 43,
                 "layer": 2, "type": "VoiceItem", "text": "hi", "character": "A"}
        record = {"idempotency_key": args["idempotency_key"],
                  "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                  "items": [{"id": "line", "item_id": "native:line", "revision": "r2"}]}
        for action, bindings, length in (
            ("plan_edit", [], 43), ("apply_edit", [], 43), ("reconcile_edit", [record], 43),
            ("reconcile_edit", [record], 42),
        ):
            reads = [
                {"characters": [{"name": "A"}]},
                {"items": [{**voice, "length": length}], "count": 1, "timeline_id": ROLLBACK_TIMELINE_ID},
                {"bindings": bindings},
            ]
            with (self.subTest(action=action, bound=bool(bindings), length=length),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=reads)),
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as posted):
                result = await server.dispatch({"action": action, **args})
                posted.assert_not_awaited()
            if length == 42:
                self.assertTrue(result["replayed"])
            elif action == "plan_edit":
                self.assertFalse(result["passed"], result)
                self.assertEqual(result["warnings"][0]["reason"], "SCENE_DURATION_EXCEEDED")
                self.assertEqual(result["warnings"][0]["actual_end_frame"], 46)
            else:
                self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT", result)
                self.assertEqual(result["conflicts"][0]["reason"], "SCENE_DURATION_EXCEEDED")

    async def test_checkpoint_and_rollback_dispatch(self):
        with patch.object(server, "ymm4_post", AsyncMock(return_value={"success": True, "checkpoint_id": "cp_" + "a" * 32})) as post:
            await server.dispatch({"action": "control", "sub_action": "checkpoint", "reason": "before apply", "backup": True})
            post.assert_awaited_once_with("/edits/checkpoint", {"reason": "before apply", "backup": True})
        checkpoint_id = "cp_" + "b" * 32
        with patch.object(server, "ymm4_post", AsyncMock(return_value={"success": True})) as post:
            await server.dispatch({"action": "control", "sub_action": "rollback", "checkpoint_id": checkpoint_id})
            post.assert_awaited_once_with("/edits/rollback", {"checkpoint_id": checkpoint_id})
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "checkpoints": []})) as get:
            await server.dispatch({"action": "get_info", "sub_action": "checkpoints"})
            get.assert_awaited_once_with("/edits/checkpoints")
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True})) as get:
            await server.dispatch({"action": "get_info", "sub_action": "checkpoints", "checkpoint_id": checkpoint_id})
            get.assert_awaited_once_with(f"/edits/checkpoints/{checkpoint_id}")
        with patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "control", "sub_action": "rollback", "checkpoint_id": "../x"})
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "control", "sub_action": "checkpoint", "backup": "yes"})
            post.assert_not_awaited()

    async def test_reused_key_with_changed_plan_stops_before_post(self):
        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"items": []}
            if path == "/edits/state":
                return {"success": True, "bindings": [one_text_record()]}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", new_callable=AsyncMock) as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan("changed")})
            posted.assert_not_awaited()
        self.assertEqual(result["error_code"], "IDEMPOTENCY_KEY_CONFLICT")

    async def test_manual_change_stops_before_post(self):
        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"items": [{"item_id": "native:caption", "revision": "r2"}]}
            if path == "/edits/state":
                return {"success": True, "bindings": [one_text_record()]}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", new_callable=AsyncMock) as posted:
            result = await server.dispatch({"action": "reconcile_edit", **one_text_plan()})
            posted.assert_not_awaited()
        self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")

    async def test_missing_item_is_added_once_by_reconcile(self):
        current = []
        posts = []

        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"items": list(current)}
            if path == "/edits/state":
                return {"success": True, "bindings": [one_text_record()]}
            raise AssertionError(path)

        async def post(path, body=None, timeout=10.0):
            del timeout
            posts.append(path)
            if path == "/items/text":
                item = {"item_id": "native:caption", "revision": "r1", "frame": body["frame"],
                        "layer": body["layer"], "length": body["length"], "type": "TextItem", "text": body["text"]}
                current.append(item)
                return {"success": True, **item}
            if path == "/edits/bindings":
                return {"success": True}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", AsyncMock(side_effect=post)):
            result = await server.dispatch({"action": "reconcile_edit", **one_text_plan()})
        self.assertTrue(result["success"])
        self.assertEqual(result["added"], 1)
        self.assertEqual(posts, ["/items/text", "/edits/bindings"])

    async def test_post_apply_mismatch_does_not_save_binding(self):
        items_calls = 0

        async def get(path):
            nonlocal items_calls
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/edits/state":
                return {"success": True, "bindings": []}
            if path == "/items":
                items_calls += 1
                return {"items": [] if items_calls == 1 else [
                    {"item_id": "native:caption", "revision": "r1", "frame": 5, "layer": 1, "length": 10,
                     "type": "TextItem", "text": "hello"}]}
            raise AssertionError(path)

        async def post(path, body=None, timeout=10.0):
            del body, timeout
            self.assertEqual(path, "/items/text")
            return {"success": True, "item_id": "native:caption", "revision": "r1",
                    "frame": 0, "layer": 1, "length": 10}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", AsyncMock(side_effect=post)) as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            self.assertEqual(posted.await_count, 1)
        self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
        self.assertEqual(result["verification_failures"][0]["fields"], ["frame"])

    async def test_post_apply_requires_consistent_live_end_before_saving_binding(self):
        native = {"item_id": "native:caption", "revision": "r1", "frame": 0, "layer": 1,
                  "length": 10, "type": "TextItem", "text": "hello"}
        current = []

        async def post(path, body, **unused):
            self.assertEqual(path, "/items/text")
            current.append({**native, "end_frame": 9, "endFrame": 10})
            return {"success": True, **native, "endFrame": 10}

        get, writes = self._patches(current, [], post)
        with get, writes as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
        self.assertEqual(result.get("error_code"), "EDIT_VERIFY_FAILED", result)
        self.assertEqual(result["verification_failures"][0]["fields"], ["end_frame"])
        posted.assert_awaited_once()

    async def test_post_apply_checks_live_media_source_before_saving_binding(self):
        args = {**one_video_plan(), "idempotency_key": "edit-clip"}
        item = video_item()
        legacy = {key: value for key, value in item.items() if key != "source_path"}
        for live, passes in (
            (item, True),
            ({**legacy, "text": item["source_path"]}, True),
            ({**legacy, "path": item["source_path"]}, True),
            ({**item, "source_path": "C:/Videos/other.mp4"}, False),
            ({**item, "source_path": "play.mp4"}, False),
            (legacy, False),
        ):
            for action in ("apply_edit", "reconcile_edit"):
                with self.subTest(live=live, action=action):
                    with (
                        patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                            {"characters": []}, {"items": []}, {"bindings": []},
                            {"success": True, "exists": True}, {"items": [live]},
                        ])),
                        patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                            {**item, "success": True}, {"success": True},
                        ])) as post,
                    ):
                        result = await server.dispatch({"action": action, **args})
                    self.assertEqual(result["success"], passes)
                    if passes:
                        self.assertEqual(post.await_args.args[0], "/edits/bindings")
                    else:
                        self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
                        self.assertEqual(result["verification_failures"][0]["fields"], ["source_path"])
                        self.assertTrue(result["outcome_unknown"])
                        self.assertEqual(post.await_count, 1)

    async def test_replay_rejects_saved_media_binding_for_another_file(self):
        args = {**one_video_plan(), "idempotency_key": "edit-clip"}
        binding = {"idempotency_key": "edit-clip",
                   "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                   "items": [{"id": "clip", "item_id": "native:clip", "revision": "r1"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": []}, {"items": [video_item(source_path="C:/Videos/other.mp4")]},
                {"bindings": [binding]},
        ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({"action": "reconcile_edit", **args})
        self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT")
        self.assertEqual(result["conflicts"][0]["reason"], "MEDIA_SOURCE_UNVERIFIED")
        post.assert_not_awaited()

    async def test_reused_media_requires_same_source_at_readback(self):
        args = {**one_video_plan(), "idempotency_key": "reuse-clip"}
        original = video_item()
        legacy = {key: value for key, value in original.items() if key != "source_path"}
        for live, passes in (
            ({**legacy, "path": "C:/Videos/play.mp4"}, True),
            ({**original, "source_path": "C:/Videos/replaced.mp4"}, False),
            (legacy, False),
        ):
            for action in ("apply_edit", "reconcile_edit"):
                with (
                    self.subTest(live=live, action=action),
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                        {"characters": []}, {"items": [original]}, {"bindings": []},
                        {"items": [live]},
                    ])),
                    patch.object(server, "ymm4_post", AsyncMock(return_value={"success": True})) as post,
                ):
                    result = await server.dispatch({"action": action, **args})
                    self.assertEqual(result["success"], passes)
                    self.assertEqual(result["added"], 0)
                    if passes:
                        self.assertEqual([call.args[0] for call in post.await_args_list],
                                         ["/edits/bindings"])
                    else:
                        self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
                        self.assertEqual(result["verification_failures"], [{
                            "id": "clip", "item_id": original["item_id"],
                            "reason": "STATE_MISMATCH", "fields": ["source_path"],
                        }])
                        post.assert_not_awaited()

    async def test_media_readback_requires_the_planned_item_type(self):
        args = {**one_video_plan(), "idempotency_key": "verify-media-type"}
        original = video_item()
        for existing in ([], [original]):
            for kind in ("AudioItem", "VideoEffectItem", None):
                with self.subTest(existing=bool(existing), kind=kind):
                    live = {**original, "type": kind}
                    reads = [{"characters": []}, {"items": existing}, {"bindings": []}]
                    if not existing:
                        reads.append({"success": True, "exists": True})
                    reads.append({"items": [live]})
                    with (
                        patch.object(server, "ymm4_get", AsyncMock(side_effect=reads)),
                        patch.object(server, "ymm4_post", AsyncMock(side_effect=[
                            {**original, "success": True}, {"success": True},
                        ])) as post,
                    ):
                        result = await server.dispatch({"action": "apply_edit", **args})
                    self.assertEqual(result.get("error_code"), "EDIT_VERIFY_FAILED")
                    self.assertEqual(result["verification_failures"][0]["fields"], ["type"])
                    self.assertEqual([call.args[0] for call in post.await_args_list],
                                     [] if existing else ["/items/video"])

    async def test_reused_media_timing_drift_cannot_be_saved_as_a_binding(self):
        # Video without an explicit length uses the observed native duration.
        args = {**one_video_plan(), "idempotency_key": "reused-media-timing"}
        args["plan"]["scenes"][0]["items"][0].pop("length")
        original = video_item()
        for changes in ({"frame": 1}, {"layer": 2}, {"length": 20}, {"length": None}):
            for action in ("apply_edit", "reconcile_edit"):
                with (
                    self.subTest(action=action, changes=changes),
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                        {"characters": []}, {"items": [original]}, {"bindings": []},
                        {"items": [{**original, **changes}]},
                    ])),
                    patch.object(server, "ymm4_post", AsyncMock(return_value={"success": True})) as post,
                ):
                    result = await server.dispatch({"action": action, **args})
                    self.assertEqual(result.get("error_code"), "EDIT_VERIFY_FAILED", result)
                    self.assertEqual(result["verification_failures"][0]["fields"], list(changes))
                    post.assert_not_awaited()

    async def test_replay_rechecks_bound_media_coordinates_and_explicit_length(self):
        args = {**one_video_plan(), "idempotency_key": "bound-media-placement"}
        binding = {"idempotency_key": args["idempotency_key"],
                   "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                   "items": [{"id": "clip", "item_id": "native:clip", "revision": "r1"}]}
        for changes in ({"frame": 1}, {"frame": False}, {"layer": 2}, {"length": 20}):
            with (
                self.subTest(changes=changes),
                patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    {"characters": []}, {"items": [video_item(**changes)]}, {"bindings": [binding]},
                ])),
                patch.object(server, "ymm4_post", new_callable=AsyncMock) as post,
            ):
                result = await server.dispatch({"action": "reconcile_edit", **args})
                self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT", result)
                self.assertEqual(result["conflicts"][0]["reason"], "MEDIA_PLACEMENT_UNVERIFIED")
                post.assert_not_awaited()

    async def test_replay_rejects_saved_media_binding_for_another_item_type(self):
        args = {**one_video_plan(), "idempotency_key": "verify-media-type"}
        binding = {"idempotency_key": args["idempotency_key"],
                   "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                   "items": [{"id": "clip", "item_id": "native:clip", "revision": "r1"}]}
        with (
            patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"characters": []}, {"items": [{**video_item(), "type": "AudioItem"}]},
                {"bindings": [binding]},
            ])),
            patch.object(server, "ymm4_post", new_callable=AsyncMock) as post,
        ):
            result = await server.dispatch({"action": "reconcile_edit", **args})
        self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT")
        self.assertEqual(result["conflicts"][0]["reason"], "MEDIA_TYPE_UNVERIFIED")
        post.assert_not_awaited()

    async def test_replay_rejects_bound_text_and_voice_at_different_placements(self):
        text = {"item_id": "native:caption", "type": "TextItem", "text": "hello",
                "frame": 0, "layer": 1, "length": 10, "revision": "r1"}
        voice_plan = {**one_voice_plan(frame=0, length=15), "idempotency_key": "bound-voice"}
        for args, current, changed_fields in (
            (one_text_plan(), text, ("frame", "layer", "length")),
            (voice_plan, voice_item(), ("frame", "layer")),
        ):
            planned = editplan.flatten_items(editplan.parse_plan(args))[0]
            record = {"idempotency_key": args["idempotency_key"],
                      "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                      "items": [{"id": planned["id"], "item_id": current["item_id"], "revision": "r1"}]}
            for action in ("apply_edit", "reconcile_edit"):
                for field in (None, *changed_fields):
                    observed = {**current, field: current[field] + 1} if field else current
                    get, writes = self._patches([observed], [{"name": "ゆっくり霊夢"}],
                                                {"success": True}, [record])
                    with self.subTest(kind=planned["kind"], action=action, field=field), get, writes as post:
                        result = await server.dispatch({"action": action, **args})
                        post.assert_not_awaited()
                        if field is None:
                            self.assertTrue(result["replayed"], result)
                        else:
                            self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT", result)
                            self.assertEqual(result["conflicts"][0]["reason"], "TEXT_PLACEMENT_MISMATCH")
                            self.assertEqual(result["conflicts"][0]["fields"], [field])

    async def test_retry_after_mismatch_stops_without_adding(self):
        current = [{"item_id": "native:caption", "revision": "r1", "type": "TextItem",
                    "text": "hello", "frame": 5, "layer": 1, "length": 10}]
        get, post = self._patches(current, [], {"success": True})
        with get, post as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            posted.assert_not_awaited()
        self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")

    async def test_post_apply_read_failure_does_not_save_binding(self):
        items_calls = 0

        async def get(path):
            nonlocal items_calls
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/edits/state":
                return {"success": True, "bindings": []}
            if path == "/items":
                items_calls += 1
                if items_calls == 2:
                    raise httpx.ConnectError("connection lost")
                return {"items": []}
            raise AssertionError(path)

        async def post(path, body=None, timeout=10.0):
            del body, timeout
            self.assertEqual(path, "/items/text")
            return {"success": True, "item_id": "native:caption", "revision": "r1",
                    "frame": 0, "layer": 1, "length": 10}

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", AsyncMock(side_effect=post)) as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            self.assertEqual(posted.await_count, 1)
        self.assertEqual(result["error_code"], "EDIT_VERIFY_FAILED")
        self.assertTrue(result["outcome_unknown"])

    async def test_binding_save_failure_is_not_success(self):
        current = []

        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"items": list(current)}
            if path == "/edits/state":
                return {"success": True, "bindings": []}
            raise AssertionError(path)

        async def post(path, body=None, timeout=10.0):
            del timeout
            if path == "/items/text":
                current.append({"item_id": "native:caption", "revision": "r1", "frame": 0,
                                "layer": 1, "length": 10, "type": "TextItem", "text": "hello"})
                return {"success": True, **current[0]}
            if path == "/edits/bindings":
                return {"success": False, "error_code": "BINDINGS_NOT_SAVED"}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", AsyncMock(side_effect=post)):
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "BINDINGS_NOT_SAVED")
        self.assertEqual(result["added"], 1)
        self.assertFalse(result["rolled_back"])

    async def test_unavailable_bindings_stop_before_post(self):
        record = one_text_record()
        item = record["items"][0]
        for state in (
            {"success": False, "error": "disk error"},
            {"success": True, "bindings": [], "error_code": "DISK_ERROR"},
            {"success": True, "bindings": [], "outcome_unknown": True},
            {"success": True, "bindings": [], "outcome_unknown": 0},
            {"success": 1, "bindings": []},
            {"success": True, "bindings": [record, record]},
            {"success": True, "bindings": [{**record, "items": None}]},
            {"success": True, "bindings": [{**record, "items": [item, {**item, "id": "other"}]}]},
            {"success": True, "bindings": [{**record, "items": [item, {**item, "item_id": "other"}]}]},
        ):
            with self.subTest(state=state):
                get = AsyncMock(side_effect=[{"characters": []}, {"items": []}, state])
                with patch.object(server, "ymm4_get", get), patch.object(
                        server, "ymm4_post", new_callable=AsyncMock) as posted:
                    result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
                posted.assert_not_awaited()
                self.assertEqual(result["error_code"], "BINDINGS_UNAVAILABLE")

    async def test_binding_receipt_fields_are_checked_against_the_save_request(self):
        plan = editplan.parse_plan(one_text_plan())
        record = one_text_record()
        receipt = {"success": True, "idempotency_key": record["idempotency_key"],
                   "plan_hash": record["plan_hash"], "item_count": 1}
        for changes, mismatches in (
            ({}, []),
            ({"outcome_unknown": False}, []),
            ({"outcome_unknown": True}, ["outcome_unknown"]),
            ({"outcome_unknown": 0}, ["outcome_unknown"]),
            ({"idempotency_key": "another-edit"}, ["idempotency_key"]),
            ({"plan_hash": "f" * 64}, ["plan_hash"]),
            ({"item_count": 0}, ["item_count"]),
            ({"item_count": True}, ["item_count"]),
        ):
            with self.subTest(changes=changes):
                saved = {**receipt, **changes}
                with patch.object(server, "ymm4_post", AsyncMock(return_value=saved)) as post:
                    error = await server._persist_edit_bindings(plan, record["items"])
                post.assert_awaited_once_with("/edits/bindings", record)
                if mismatches:
                    self.assertEqual(error["error_code"], "BINDINGS_NOT_SAVED")
                    self.assertEqual(error["mismatched_fields"], mismatches)
                else:
                    self.assertIsNone(error)

    async def test_binding_for_an_item_outside_the_plan_stops_before_editing(self):
        record = one_text_record()
        unexpected = {"id": "other", "item_id": "native:other", "revision": "r2"}
        record["items"].append(unexpected)
        for action in ("plan_edit", "apply_edit", "reconcile_edit"):
            with self.subTest(action=action):
                get = AsyncMock(side_effect=[
                    {"characters": []}, {"items": []}, {"bindings": [record]}, {"items": []},
                ])
                with patch.object(server, "ymm4_get", get), patch.object(
                        server, "ymm4_post", new_callable=AsyncMock) as posted:
                    result = await server.dispatch({"action": action, **one_text_plan()})
                posted.assert_not_awaited()
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "EDIT_STATE_CONFLICT")
                self.assertEqual(result["unexpected_binding_ids"], ["other"])
                self.assertFalse(result["rolled_back"])

    async def test_partial_edit_reports_unconfirmed_binding_save(self):
        for saved in (None, {}, {"success": 1}, {"success": True, "error": "disk error"},
                      {"success": True, "item_count": 0},
                      ValueError("invalid JSON")):
            with self.subTest(saved=saved):
                get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], [
                    {"success": True, "item_id": "native:bg", "revision": "r1", "frame": 0, "length": 300},
                    {"success": False, "error": "voice generation failed"},
                    saved,
                ])
                with get, posted:
                    result = await server.dispatch({"action": "apply_edit", "atomic_scenes": False, **sample_plan()})
                self.assertEqual(result["error_code"], "EDIT_PARTIAL_FAILURE")
                self.assertEqual(result["added"], 1)
                self.assertEqual(result["warning"], "BINDINGS_NOT_SAVED")
                self.assertEqual(result["binding_error"]["error_code"], "BINDINGS_NOT_SAVED")

    async def test_partial_apply_does_not_save_an_unverified_binding_revision(self):
        for receipt_revision in ({}, {"revision": None}, {"revision": ""},
                                 {"revision": " "}, {"revision": 1}, {"revision": "r1"}):
            with self.subTest(receipt_revision=receipt_revision):
                added = {"success": True, "item_id": "native:bg", "frame": 0,
                         "layer": 0, "length": 300, **receipt_revision}
                get, posted = self._patches([], [{"name": "ゆっくり霊夢"}], [
                    added, {"success": False, "error": "voice generation failed"}, {"success": True},
                ])
                with get, posted as post:
                    result = await server.dispatch({"action": "apply_edit", "atomic_scenes": False,
                                                    **sample_plan()})

                self.assertEqual(result["error_code"], "EDIT_PARTIAL_FAILURE")
                self.assertEqual(result["added"], 1)
                self.assertEqual(result["details"][0]["item_id"], "native:bg")
                self.assertEqual(result["failure"]["error"], "voice generation failed")
                calls = [entry.args[0] for entry in post.await_args_list]
                if receipt_revision == {"revision": "r1"}:
                    self.assertEqual(calls, ["/items/video", "/items/voice", "/edits/bindings"])
                    self.assertNotIn("binding_error", result)
                else:
                    self.assertEqual(calls, ["/items/video", "/items/voice"])
                    self.assertEqual(result["warning"], "BINDINGS_NOT_SAVED")
                    self.assertEqual(result["binding_error"]["invalid_revision_ids"],
                                     [result["details"][0]["id"]])

    async def test_invalid_initial_items_stop_before_post(self):
        async def get(path):
            if path == "/characters":
                return {"success": True, "characters": []}
            if path == "/items":
                return {"success": True, "items": None}
            raise AssertionError(path)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)), patch.object(
                server, "ymm4_post", new_callable=AsyncMock) as posted:
            result = await server.dispatch({"action": "apply_edit", **one_text_plan()})
            posted.assert_not_awaited()
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")

    async def test_get_edit_state_and_skill_prompt(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True, "scenes": []})) as get:
            await server.dispatch({"action": "get_info", "sub_action": "edit_state"})
            get.assert_awaited_once_with("/edits/state")
        import mcp_skills
        prompt = await mcp_skills.get_prompt("jikkyou", {"theme": "ボス戦"})
        self.assertIn("plan_edit", prompt.messages[0].content.text)
        self.assertIn("reconcile_edit", prompt.messages[0].content.text)
        self.assertIn("control/checkpoint", prompt.messages[0].content.text)
        self.assertIn("control/rollback", prompt.messages[0].content.text)

    async def test_project_settings_cannot_verify_another_live_timeline(self):
        args = {**one_text_plan(), "check_project_settings": True}
        project = editplan.parse_plan(args)["project"]
        timeline = "timeline:" + "a" * 32
        current = {"items": [], "count": 0, "timeline_id": timeline}
        for variant in ({}, {"timeline_id": "timeline:" + "b" * 32}, {"timeline_id": None}):
            with (self.subTest(variant=variant),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      {"characters": []}, current, {"bindings": []},
                      {"success": True, **project, **variant},
                  ])), patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch({"action": "apply_edit", **args})
                self.assertEqual(result.get("error_code"), "PROJECT_TIMELINE_MISMATCH", result)
                post.assert_not_awaited()

if __name__ == "__main__":
    unittest.main()
