"""The quality gate must include actual visual/audio results and reject stale history."""
import unittest
from unittest.mock import AsyncMock, patch

import editing
import server


class CompositeQaTests(unittest.IsolatedAsyncioTestCase):
    async def test_structural_qa_rejects_mismatched_or_invalid_item_count(self):
        for action in ("validate", "qa_gate"):
            for count in (2, -1, True, 0.0, "0", None):
                with self.subTest(action=action, count=count), patch.object(
                        server, "ymm4_get", AsyncMock(return_value={"items": [], "count": count})):
                    result = await server.dispatch({"action": action})
                self.assertFalse(result["passed"])
                self.assertEqual(result["error_code"], "ITEMS_INVENTORY_INCOMPLETE")
                self.assertNotIn("qa", result)

    async def test_unverifiable_initial_inventory_stops_before_supplemental_checks(self):
        item = {"item_id": "voice:1", "frame": 0, "layer": 1, "length": 30}
        for items, expected_issue in (
                ([item, {**item, "frame": 30}], "DUPLICATE_ITEM_ID"),
                ([{**item, "item_id": ""}], "INVALID_ITEM_ID"),
                ([{**item, "revision": 1}], None),
                ([{**item, "type": {"kind": "VoiceItem"}}], None),
                ([{**item, "text": {"value": "voice"}}], None),
                ([{**item, "source_path": "C:/media\u202e/clip.mp4"}], None),
                ([{**item, "revision": float("nan")}], None)):
            snapshot = {"items": items, "count": len(items)}
            for extra in ({}, {"export_check": {"path": "C:/done.mp4"}}):
                with (self.subTest(items=items, extra=extra),
                      patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)) as get):
                    result = await server.dispatch({"action": "qa_gate", **extra})
                    self.assertEqual(result.get("error_code"), "QA_SNAPSHOT_VERIFY_UNKNOWN")
                    self.assertFalse(result["success"])
                    self.assertFalse(result["passed"])
                    self.assertNotIn("decision", result)
                    if expected_issue is not None:
                        self.assertIn(expected_issue, {issue["code"] for issue in result["details"]["issues"]})
                    get.assert_awaited_once_with("/items")

    async def test_composite_qa_rejects_incomplete_readback(self):
        replies = [{"items": [], "count": 0}, {"success": True, "passed": True, "issues": []},
                   {"items": [], "count": 1}]
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=replies)):
            result = await server.dispatch({"action": "qa_gate", "export_check": {"path": "C:/done.mp4"}})
        self.assertFalse(result["passed"])
        self.assertEqual(result["error_code"], "QA_ITEMS_INVENTORY_INCOMPLETE")
        self.assertNotIn("qa", result)

    async def test_unknown_timeline_status_cannot_certify_initial_or_final_inventory(self):
        clean = {"success": True, "items": [], "count": 0, "outcome_unknown": False}
        check = {"success": True, "passed": True, "issues": []}
        for flag in (True, None, 0):
            unknown = {**clean, "outcome_unknown": flag}
            for args, replies, code in (
                ({"action": "validate"}, [unknown], "ITEMS_UNAVAILABLE"),
                ({"action": "qa_gate"}, [unknown], "ITEMS_UNAVAILABLE"),
                ({"action": "qa_gate", "export_check": {"path": "C:/done.mp4"}},
                 [clean, check, unknown], "QA_ITEMS_UNAVAILABLE"),
            ):
                with self.subTest(flag=flag, args=args), patch.object(
                        server, "ymm4_get", AsyncMock(side_effect=replies)):
                    result = await server.dispatch(args)
                    self.assertEqual(result.get("error_code"), code)
                    self.assertFalse(result["passed"])
                    self.assertNotIn("decision", result)
                    self.assertNotIn("qa", result)

    async def test_contradictory_qa_check_is_not_used_as_success_evidence(self):
        clean = {"success": True, "passed": True, "issues": []}
        for marker in ({"outcome_unknown": True}, {"outcome_unknown": None},
                       {"outcome_unknown": 0}, {"error": "failed"}, {"error_code": None}):
            with self.subTest(marker=marker), patch.object(server, "ymm4_get", AsyncMock(
                    side_effect=[{"items": []}, {**clean, **marker}, {"items": []}])) as get:
                result = await server.dispatch({"action": "qa_gate",
                                                "export_check": {"path": "C:/done.mp4"}})
                self.assertEqual(result.get("error_code"), "QA_CHECK_FAILED")
                self.assertEqual(result["check"], "export")
                self.assertFalse(result["passed"])
                self.assertNotIn("qa", result)
                self.assertEqual(get.await_count, 2)

    def test_composite_and_history_helpers_reject_uncertain_success(self):
        structural = editing.validate_timeline([])
        clean = {"success": True, "passed": True, "issues": []}
        for marker in ({"outcome_unknown": True}, {"error": "failed"}, {"error_code": None}):
            with self.subTest(marker=marker):
                with self.assertRaisesRegex(ValueError, "complete QA report"):
                    editing.combine_qa_reports(structural, {"export": {**clean, **marker}},
                                               {"export": {"path": "C:/done.mp4"}})
                with self.assertRaisesRegex(ValueError, "successful validate reports"):
                    editing.evaluate_qa_gate(structural, [{**structural, **marker}])

    async def test_composite_qa_requires_the_same_timeline_even_for_identical_items(self):
        timeline_id = "timeline:" + "a" * 32
        legacy = {"items": [], "count": 0}
        active = {**legacy, "timeline_id": timeline_id}
        clean = {"success": True, "passed": True, "issues": []}
        for before, after, error in (
            (active, active, None),
            (active, {**active, "timeline_id": "timeline:" + "b" * 32}, "QA_TIMELINE_CHANGED"),
            (active, legacy, "QA_TIMELINE_ID_UNAVAILABLE"),
            (legacy, active, "QA_TIMELINE_ID_UNAVAILABLE"),
            (active, {**legacy, "timeline_id": None}, "QA_TIMELINE_ID_UNAVAILABLE"),
            ({**legacy, "timeline_id": "invalid"}, active, "QA_TIMELINE_ID_UNAVAILABLE"),
            (legacy, legacy, None),
        ):
            with self.subTest(before=before, after=after), \
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=[before, clean, after])):
                result = await server.dispatch({"action": "qa_gate",
                                                "export_check": {"path": "C:/done.mp4"}})
            self.assertEqual(result.get("error_code"), error)
            if error:
                self.assertFalse(result["passed"])
                self.assertNotIn("qa", result)
            else:
                self.assertEqual(result["decision"], "pass")

    async def test_qa_history_does_not_follow_a_different_timeline_with_identical_items(self):
        items = [{"item_id": "same-item", "frame": 0, "layer": 0, "length": 10}]
        original = {"items": items, "count": 1, "timeline_id": "timeline:" + "a" * 32}
        switched = {**original, "timeline_id": "timeline:" + "b" * 32}
        args = {"action": "qa_gate", "duration": 5}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[original, switched])):
            first = await server.dispatch(args)
            self.assertEqual(first["decision"], "repair")
            with self.assertRaisesRegex(ValueError, "same live timeline"):
                await server.dispatch({**args, "qa_history": [first["qa"]]})

    async def test_validation_and_gate_keep_history_on_the_same_live_timeline(self):
        current = {"items": [], "count": 0, "timeline_id": "timeline:" + "a" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=current)):
            report = await server.dispatch({"action": "validate"})
            self.assertEqual(report["timeline_id"], current["timeline_id"])
            result = await server.dispatch({"action": "qa_gate", "qa_history": [report]})
        self.assertEqual(result["decision"], "pass")
        self.assertEqual(result["qa"]["timeline_id"], current["timeline_id"])
        self.assertEqual(result["score_delta"], 0)

    async def test_qa_history_cannot_mix_identified_and_legacy_inventory(self):
        legacy = {"items": [], "count": 0}
        identified = {**legacy, "timeline_id": "timeline:" + "a" * 32}
        for previous, current in ((legacy, identified), (identified, legacy)):
            with self.subTest(previous=previous, current=current), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=[previous, current])):
                report = await server.dispatch({"action": "validate"})
                with self.assertRaisesRegex(ValueError, "same live timeline"):
                    await server.dispatch({"action": "qa_gate", "qa_history": [report]})

    async def test_unavailable_timeline_identity_does_not_produce_a_qa_report(self):
        for action in ("validate", "qa_gate"):
            for identity in (None, "", True, "timeline:short"):
                with self.subTest(action=action, identity=identity), patch.object(
                        server, "ymm4_get", AsyncMock(return_value={
                            "items": [], "count": 0, "timeline_id": identity})):
                    result = await server.dispatch({"action": action})
                self.assertFalse(result["passed"])
                self.assertIn("TIMELINE_ID_UNAVAILABLE", result["error_code"])
                self.assertNotIn("decision", result)

    async def test_export_qa_failure_blocks_final_gate(self):
        async def get(path):
            if path == "/items":
                return {"success": True, "items": []}
            self.assertIn("/media/export-qa?path=C%3A%2Fdone.mp4", path)
            return {"success": True, "passed": False, "issues": [
                {"code": "AUDIO_STREAM_MISSING", "severity": "error"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            result = await server.dispatch({"action": "qa_gate", "export_check": {
                "path": "C:/done.mp4", "require_audio": True}})
        self.assertEqual(result["decision"], "repair")
        self.assertEqual(result["qa"]["issues"][0]["source"], "export")

    async def test_export_criteria_are_part_of_history(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=lambda path:
                {"success": True, "items": []} if path == "/items" else
                {"success": True, "passed": True, "issues": []})):
            first = await server.dispatch({"action": "qa_gate", "export_check": {"path": "C:/done.mp4"}})
            with self.assertRaisesRegex(ValueError, "same validation criteria"):
                await server.dispatch({"action": "qa_gate", "export_check": {"path": "C:/other.mp4"},
                                       "qa_history": [first["qa"]]})

    async def test_audio_error_blocks_structurally_clean_timeline(self):
        async def get(path):
            if path == "/items":
                return {"success": True, "items": []}
            return {"success": True, "passed": False, "issues": [
                {"code": "LONG_SILENCE", "severity": "error", "startSeconds": 0, "endSeconds": 3}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=get)):
            result = await server.dispatch({"action": "qa_gate", "audio_check": {"path": "C:/audio.wav"}})
        self.assertEqual(result["decision"], "repair")
        self.assertEqual(result["qa"]["issues"][0]["source"], "audio")
        self.assertFalse(result["qa"]["passed"])

    async def test_visual_failure_does_not_pass_or_pollute_history(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"items": []})), \
             patch.object(server, "run_visual_qa", AsyncMock(return_value={
                 "success": False, "passed": False, "error": "capture failed"})):
            result = await server.dispatch({"action": "qa_gate", "visual_check": {"end_frame": 30}})
        self.assertEqual(result["error_code"], "QA_CHECK_FAILED")
        self.assertFalse(result["passed"])

    async def test_gate_detects_improvement_and_checks_same_criteria(self):
        bad = {"success": True, "passed": False, "issues": [
            {"code": "BLACK_FRAME", "severity": "error", "start_frame": 0, "end_frame": 30}]}
        clean = {"success": True, "passed": True, "issues": []}
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"items": []})), \
             patch.object(server, "run_visual_qa", AsyncMock(side_effect=[bad, clean, clean])):
            args = {"action": "qa_gate", "visual_check": {"end_frame": 30, "black_as_error": True}}
            first = await server.dispatch(args)
            self.assertEqual(first["qa"]["issues"][0]["frame_range"], [0, 30])
            second = await server.dispatch({**args, "qa_history": [first["qa"]]})
            self.assertEqual((second["decision"], second["score_delta"]), ("pass", 20))
            with self.assertRaisesRegex(ValueError, "same validation criteria"):
                await server.dispatch({**args, "visual_check": {"end_frame": 60, "black_as_error": True},
                                       "qa_history": [first["qa"]]})

    def test_inconsistent_external_report_is_rejected(self):
        structural = editing.validate_timeline([])
        with self.assertRaisesRegex(ValueError, "disagrees"):
            editing.combine_qa_reports(structural, {"visual": {
                "success": True, "passed": False, "issues": []}}, {"visual": {"end_frame": 30}})
        with self.assertRaisesRegex(ValueError, "disagrees"):
            editing.combine_qa_reports(structural, {"visual": {
                "success": True, "passed": True,
                "issues": [{"code": "BLACK_FRAME", "severity": "error"}]}},
                {"visual": {"end_frame": 30}})

    def test_moved_silence_does_not_look_stalled(self):
        structural = editing.validate_timeline([])
        criteria = {"audio": {"path": "C:/audio.wav"}}
        def report(start):
            return editing.combine_qa_reports(structural, {"audio": {
                "success": True, "passed": False, "issues": [
                    {"code": "LONG_SILENCE", "severity": "error",
                     "startSeconds": start, "endSeconds": start + 3}]}}, criteria)
        self.assertEqual(editing.evaluate_qa_gate(report(10), [report(0)])["reason_code"],
                         "QA_ISSUES_REMAIN")

    def test_qa_stall_ignores_order_of_affected_item_ids(self):
        structural = editing.validate_timeline([])
        def report(item_ids):
            return editing.combine_qa_reports(structural, {"visual": {
                "success": True, "passed": False, "issues": [
                    {"code": "OVERLAP", "severity": "error", "item_ids": item_ids}]}},
                {"visual": {"end_frame": 30}})
        decision = editing.evaluate_qa_gate(report(["b", "a"]), [report(["a", "b"])])
        self.assertEqual(decision["reason_code"], "QA_STALLED")


if __name__ == "__main__":
    unittest.main()
