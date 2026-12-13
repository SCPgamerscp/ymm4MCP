"""Reject ambiguous or malformed native additions during EditPlan verification."""
import unittest
from unittest.mock import AsyncMock, patch

import editplan
import server


def detail(item_id="native:1", **overrides):
    result = {"revision": "r1", "frame": 0, "layer": 1, "length": 20}
    result.update(overrides)
    return {"id": "caption", "op": "add", "item_id": item_id, "result": result}


def current(item_id="native:1", **overrides):
    item = {"item_id": item_id, "revision": "r1", "frame": 0,
            "layer": 1, "length": 20}
    item.update(overrides)
    return item


class AppliedItemIntegrityTests(unittest.TestCase):
    def test_valid_addition_still_verifies(self):
        self.assertEqual(editplan.verify_applied_items([detail()], [current()]), [])

    def test_rejects_unhashable_or_blank_claimed_item_ids(self):
        for bad in ([], {}, None, ""):
            with self.subTest(bad=repr(bad)):
                failures = editplan.verify_applied_items([detail(bad)], [current()])
                self.assertEqual(failures[0]["reason"], "ITEM_NOT_UNIQUE")

    def test_two_additions_cannot_claim_the_same_native_item(self):
        claims = [detail(), {**detail(), "id": "caption-2"}]
        failures = editplan.verify_applied_items(claims, [current()])
        self.assertEqual(failures, [{"id": "caption-2", "item_id": "native:1",
                                     "reason": "ITEM_REUSED"}])

    def test_bool_and_float_numeric_readbacks_never_match_integers(self):
        for field in ("frame", "layer", "length"):
            expected_value = detail()["result"][field]
            for invalid in (True, float(expected_value)):
                with self.subTest(field=field, invalid=invalid):
                    failures = editplan.verify_applied_items([detail()], [
                        current(**{field: invalid})])
                    self.assertEqual(failures[0]["reason"], "STATE_MISMATCH")
                    self.assertIn(field, failures[0]["fields"])

    def test_bool_or_float_expected_values_do_not_match_host_integers(self):
        for field in ("frame", "layer", "length"):
            expected_value = detail()["result"][field]
            for invalid in (True, float(expected_value)):
                with self.subTest(field=field, invalid=invalid):
                    failures = editplan.verify_applied_items([
                        detail(**{field: invalid})], [current()])
                    self.assertIn(field, failures[0]["fields"])

    def test_revision_must_be_nonempty_text_on_both_sides(self):
        for bad in (1, True, "", None):
            with self.subTest(bad=bad):
                self.assertIn("revision", editplan.verify_applied_items([
                    detail()], [current(revision=bad)])[0]["fields"])
                self.assertIn("revision", editplan.verify_applied_items([
                    detail(revision=bad)], [current()])[0]["fields"])

    def test_non_dict_add_result_fails_closed(self):
        malformed = {**detail(), "result": None}
        failures = editplan.verify_applied_items([malformed], [current()])
        self.assertEqual(failures[0]["reason"], "STATE_MISMATCH")

    def test_voice_verification_distinguishes_legacy_and_unknown_speakers(self):
        claim = {**detail(), "kind": "voice", "requested_text": "Hello",
                 "requested_character": "Alice"}
        voice = current(type="VoiceItem", text="Hello")
        for item in (voice, {**voice, "character": "Alice"}):
            self.assertEqual(editplan.verify_applied_items([claim], [item]), [])
        failures = editplan.verify_applied_items([claim], [{**voice, "character": None}])
        self.assertEqual(failures[0]["fields"], ["character"])

    def test_face_and_portrait_reuse_their_own_native_types(self):
        face = current("native:face", type="YukkuriMovieMaker.Project.Items.TachieFaceItem", text="霊夢")
        portrait = {**face, "item_id": "native:portrait", "type": "TachieItem", "layer": 2}
        plan = editplan.parse_plan({"plan": {"scenes": [{"id": "scene", "items": [
            {"id": kind, "type": kind, "character": "霊夢", "frame": 0, "layer": layer, "length": 20}
            for kind, layer in (("face", 1), ("tachie", 2))
        ]}]}})
        preview = editplan.diff_plan(plan, [face, portrait])
        self.assertTrue(preview["passed"])
        self.assertEqual([op["item_id"] for op in preview["ops"]], ["native:face", "native:portrait"])
        state = editplan.to_edit_state([face, portrait])
        self.assertEqual([item["type"] for item in state["scenes"][0]["items"]], ["face", "tachie"])

    def test_record_cannot_replay_a_face_as_a_portrait(self):
        plan = editplan.parse_plan({"plan": {"scenes": [{"id": "scene", "items": [
            {"id": "portrait", "type": "tachie", "character": "霊夢", "frame": 0, "layer": 1, "length": 20}
        ]}]}})
        face = current(type="TachieFaceItem", text="霊夢")
        record = {"plan_hash": editplan.plan_hash(plan), "items": [
            {"id": "portrait", "item_id": face["item_id"], "revision": face["revision"]}]}
        conflict = editplan.binding_conflict(plan, [face], record)
        self.assertEqual(conflict["conflicts"][0]["reason"], "ITEM_TYPE_UNVERIFIED")
        self.assertEqual(conflict["conflicts"][0]["fields"], ["type"])
        self.assertIsNone(editplan.replay_record(plan, [face], record))

    def test_readback_rejects_wrong_native_face_type(self):
        claim = {**detail(), "kind": "face"}
        self.assertEqual(editplan.verify_applied_items([claim], [current(type="TachieFaceItem")]), [])
        for native_type in ("TachieItem", "NotTachieFaceItem", None):
            with self.subTest(native_type=native_type):
                failures = editplan.verify_applied_items([claim], [current(type=native_type)])
                self.assertEqual(failures[0]["fields"], ["type"])


class EditPlanVoiceCharacterTests(unittest.IsolatedAsyncioTestCase):
    async def test_apply_and_replay_check_the_observed_speaker(self):
        args = {"action": "apply_edit", "idempotency_key": "episode",
                "plan": {"scenes": [{"id": "intro", "items": [
                    {"id": "line", "type": "dialogue", "text": "Hello",
                     "character": "Alice", "layer": 1, "frame": 0},
                ]}]}}
        voice = current(type="VoiceItem", text="Hello", character="Bob")
        timeline_id = "timeline:" + "a" * 32
        characters = {"success": True, "characters": [{"name": "Alice"}, {"name": "Bob"}]}
        empty = {"success": True, "items": [], "count": 0, "timeline_id": timeline_id}
        observed = {**empty, "items": [voice], "count": 1}
        unbound = {"success": True, "bindings": []}
        receipt = {"success": True, "verified": True, **voice, "character": "Alice"}
        with (patch.object(server, "ymm4_get",
                           AsyncMock(side_effect=[characters, empty, unbound, observed])),
              patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post):
            applied = await server.dispatch(args)
            self.assertEqual(applied.get("error_code"), "EDIT_VERIFY_FAILED", applied)
            self.assertEqual(applied["verification_failures"][0]["fields"], ["character"])
            self.assertEqual([entry.args[0] for entry in post.await_args_list], ["/items/voice"])

        binding = {"success": True, "bindings": [
            {"idempotency_key": "episode", "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
             "items": [{"id": "line", "item_id": voice["item_id"], "revision": voice["revision"]}]},
        ]}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[characters, observed, binding])),
              patch.object(server, "ymm4_post", AsyncMock()) as post):
            replay = await server.dispatch(args)
            self.assertEqual(replay.get("error_code"), "EDIT_STATE_CONFLICT", replay)
            self.assertEqual(replay["conflicts"][0]["fields"], ["character"])
            post.assert_not_awaited()


class EditPlanFaceTypeTests(unittest.IsolatedAsyncioTestCase):
    async def test_replay_checks_bound_portrait_and_face_placement(self):
        for kind, native_type in (("tachie", "TachieItem"), ("face", "TachieFaceItem")):
            args = {"idempotency_key": "episode",
                    "plan": {"scenes": [{"id": "intro", "items": [
                        {"id": "character", "type": kind, "character": "Alice",
                         "layer": 1, "frame": 0, "length": 20},
                    ]}]}}
            item = current(type=native_type)
            bindings = {"bindings": [
                {"idempotency_key": "episode", "plan_hash": editplan.plan_hash(editplan.parse_plan(args)),
                 "items": [{"id": "character", "item_id": item["item_id"], "revision": item["revision"]}]},
            ]}
            for action in ("apply_edit", "reconcile_edit"):
                for changes in ({}, {"frame": 1}, {"layer": 2}, {"length": 21}):
                    with self.subTest(kind=kind, action=action, changes=changes):
                        gets = [{"characters": [{"name": "Alice"}]},
                                {"items": [{**item, **changes}]}, bindings]
                        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                              patch.object(server, "ymm4_post", AsyncMock()) as post):
                            result = await server.dispatch({"action": action, **args})
                        post.assert_not_awaited()
                        if changes:
                            self.assertEqual(result.get("error_code"), "EDIT_STATE_CONFLICT", result)
                            self.assertEqual(result["conflicts"][0]["reason"], "ITEM_PLACEMENT_MISMATCH")
                            self.assertEqual(result["conflicts"][0]["fields"], list(changes))
                        else:
                            self.assertTrue(result.get("replayed"), result)

    def test_replay_accepts_host_timing_for_implicit_portrait_placement(self):
        plan = editplan.parse_plan({"plan": {"scenes": [{"id": "intro", "items": [
            {"id": "portrait", "type": "tachie", "character": "Alice"},
        ]}]}})
        item = current(type="TachieItem", frame=5, length=25, layer=0)
        record = {"plan_hash": editplan.plan_hash(plan), "items": [
            {"id": "portrait", "item_id": item["item_id"], "revision": item["revision"]},
        ]}
        self.assertTrue(editplan.replay_record(plan, [item], record)["replayed"])

    async def test_wrong_face_type_stops_apply_before_saving_bindings(self):
        args = {"action": "apply_edit", "idempotency_key": "episode",
                "plan": {"scenes": [{"id": "intro", "items": [
                    {"id": "expression", "type": "face", "character": "Alice",
                     "layer": 1, "frame": 0, "length": 20},
                ]}]}}
        empty = {"success": True, "items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        wrong_item = current(type="TachieItem", text="Alice")
        for stage in ("receipt", "readback"):
            with self.subTest(stage=stage):
                gets = [{"characters": [{"name": "Alice"}]}, empty, {"bindings": []}]
                receipt = {"success": True, "verified": True, **wrong_item}
                if stage == "readback":
                    receipt["type"] = "TachieFaceItem"
                    gets.append({**empty, "items": [wrong_item], "count": 1})
                with (patch.object(server, "ymm4_get", AsyncMock(side_effect=gets)),
                      patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post):
                    result = await server.dispatch(args)
                if stage == "receipt":
                    self.assertEqual(result.get("error_code"), "EDIT_ADD_CONTENT_UNVERIFIED", result)
                else:
                    self.assertEqual(result.get("error_code"), "EDIT_VERIFY_FAILED", result)
                    self.assertEqual(result["verification_failures"][0]["fields"], ["type"])
                self.assertEqual([call.args[0] for call in post.await_args_list], ["/items/face"])


if __name__ == "__main__":
    unittest.main()
