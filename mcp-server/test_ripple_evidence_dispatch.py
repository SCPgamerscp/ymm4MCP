"""MCP dispatch regression: capture and verify against server-owned evidence."""
import unittest
from unittest.mock import AsyncMock, patch

import httpx

import server


def snapshot(*items):
    return {"success": True, "count": len(items), "items": list(items)}


BEFORE = snapshot(
    {"item_id": "cut", "frame": 10, "length": 10, "layer": 1, "revision": "r1"},
    {"item_id": "later", "frame": 20, "length": 10, "layer": 1, "revision": "r2"})
PROJECT = {"success": True, "projectPath": "C:/projects/movie.ymmp"}
OTHER_PROJECT = {"success": True, "projectPath": "C:/projects/other.ymmp"}

AFTER = snapshot(
    {"item_id": "later", "frame": 10, "length": 10, "layer": 1, "revision": "r3"})


class RippleEvidenceDispatchTests(unittest.IsolatedAsyncioTestCase):
    def plan_args(self):
        return {"action": "plan_ripple_delete", "start_frame": 10,
                "end_frame": 20, "layers": [1],
                "expected_revisions": {"cut": "r1", "later": "r2"},
                "capture_evidence": True}

    async def test_server_captured_preedit_inventory_is_used(self):
        with (patch.object(server, "ymm4_get", new_callable=AsyncMock,
                           side_effect=[PROJECT, BEFORE, PROJECT, PROJECT, AFTER, PROJECT]) as get,
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            plan = await server.dispatch(self.plan_args())
            self.assertTrue(plan["success"])
            self.assertFalse(plan["executable"])
            self.assertEqual(plan["evidence_source"], "server_captured_host_inventory")
            result = await server.dispatch(
                {"action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertTrue(result["passed"])
        self.assertFalse(result["atomicity_verified"])
        self.assertFalse(plan["timeline_identity_captured"])
        self.assertFalse(result["timeline_identity_checked"])
        self.assertEqual(result["before_sha256"], plan["before_sha256"])
        self.assertEqual(get.await_count, 6)
        post.assert_not_awaited()

    async def test_plan_id_cannot_be_combined_with_forged_before(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "verify_ripple_delete",
                                       "plan_id": "arbitrary",
                                       "before_snapshot": AFTER})
            get.assert_not_awaited()

    async def test_capture_rejects_inconsistent_project_video_settings(self):
        project = {**PROJECT, "fps": 60, "width": 1920, "height": 1080}
        for other, code in (({**project, "fps": 30}, "RIPPLE_PROJECT_SETTINGS_CHANGED"),
                            ({**project, "fps": 60.0}, "RIPPLE_PROJECT_SETTINGS_UNAVAILABLE"),
                            ({**project, "width": None}, "RIPPLE_PROJECT_SETTINGS_CHANGED")):
            with (self.subTest(other=other),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[project, BEFORE, other])),
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                result = await server.dispatch(self.plan_args())
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], code)
                self.assertNotIn("plan_id", result)
                post.assert_not_awaited()

    async def test_captured_plan_checks_settings_even_when_item_geometry_matches(self):
        settings = {"fps": 60, "width": 1920, "height": 1080}
        project = {**PROJECT, **settings}
        for other, mismatches in ((project, []),
                                  ({**project, "fps": 30}, ["fps"]),
                                  ({**project, "height": 720}, ["height"]),
                                  ({**project, "width": None, "height": 720}, ["width", "height"])):
            with (self.subTest(other=other),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      project, BEFORE, project, other, AFTER, other])),
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                plan = await server.dispatch(self.plan_args())
                self.assertTrue(plan["success"])
                result = await server.dispatch({"action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
                if mismatches:
                    self.assertFalse(result["passed"])
                    self.assertEqual(result["error_code"], "RIPPLE_PROJECT_SETTINGS_CHANGED")
                    self.assertEqual(result["mismatched_fields"], mismatches)
                else:
                    self.assertTrue(result["passed"])
                    self.assertEqual(result["project_video_settings_checked"], settings)
                post.assert_not_awaited()

    async def test_settings_change_during_readback_cannot_certify_the_plan(self):
        project = {**PROJECT, "fps": 60}
        with (patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                  project, BEFORE, project, {**project, "fps": 30}, AFTER, project])),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            plan = await server.dispatch(self.plan_args())
            result = await server.dispatch({"action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertFalse(result["passed"])
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_SETTINGS_CHANGED")
        post.assert_not_awaited()

    async def test_unknown_plan_id_does_not_read_host(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            result = await server.dispatch(
                {"action": "verify_ripple_delete", "plan_id": "not-a-real-id"})
            self.assertEqual(result["error_code"], "RIPPLE_EVIDENCE_UNAVAILABLE")
            get.assert_not_awaited()

    async def test_capture_connection_failures_have_structured_errors(self):
        for reads, code in (
            ([httpx.ConnectError("project disconnected")], "RIPPLE_PROJECT_UNAVAILABLE"),
            ([PROJECT, ValueError("malformed inventory JSON")], "RIPPLE_SNAPSHOT_UNAVAILABLE"),
            ([PROJECT, RecursionError("inventory JSON could not be decoded")],
             "RIPPLE_SNAPSHOT_UNAVAILABLE"),
            ([PROJECT, BEFORE, httpx.ReadTimeout("project timed out")], "RIPPLE_PROJECT_UNAVAILABLE"),
        ):
            with self.subTest(code=code, reads=len(reads)), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=reads)) as get:
                result = await server.dispatch(self.plan_args())
                self.assertFalse(result["success"])
                self.assertFalse(result["executable"])
                self.assertEqual(result["error_code"], code)
                self.assertNotIn("plan_id", result)
                self.assertEqual(get.await_count, len(reads))

    async def test_verification_can_be_retried_after_host_read_failure(self):
        for reads, code in (
            ([httpx.ConnectError("project disconnected")], "RIPPLE_PROJECT_UNAVAILABLE"),
            ([PROJECT, ValueError("malformed inventory JSON")], "RIPPLE_AFTER_SNAPSHOT_INVALID"),
            ([PROJECT, RecursionError("inventory JSON could not be decoded")],
             "RIPPLE_AFTER_SNAPSHOT_INVALID"),
            ([PROJECT, AFTER, httpx.ReadTimeout("project timed out")], "RIPPLE_PROJECT_UNAVAILABLE"),
        ):
            with self.subTest(code=code, reads=len(reads)), patch.object(server, "ymm4_get", AsyncMock(
                    side_effect=[PROJECT, BEFORE, PROJECT, *reads, PROJECT, AFTER, PROJECT])) as get:
                plan = await server.dispatch(self.plan_args())
                verify = {"action": "verify_ripple_delete", "plan_id": plan["plan_id"]}
                result = await server.dispatch(verify)
                self.assertFalse(result["success"])
                self.assertFalse(result["passed"])
                self.assertEqual(result["error_code"], code)
                self.assertEqual(get.await_count, 3 + len(reads))
                self.assertTrue((await server.dispatch(verify))["passed"])

    async def test_incomplete_host_snapshot_cannot_be_captured(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          side_effect=[PROJECT, {"items": BEFORE["items"]}, PROJECT]):
            result = await server.dispatch(self.plan_args())
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "RIPPLE_EVIDENCE_UNAVAILABLE")
        self.assertNotIn("plan_id", result)

    async def test_captured_timeline_identity_must_match_live_readback(self):
        timeline_id = "timeline:" + "a" * 32
        project = {**PROJECT, "timeline_id": timeline_id}
        before = {**BEFORE, "timeline_id": timeline_id}
        for after, expected_error in (
            ({**AFTER, "timeline_id": timeline_id}, None),
            ({**AFTER, "timeline_id": "timeline:" + "b" * 32}, "RIPPLE_TIMELINE_CHANGED"),
            (AFTER, "RIPPLE_TIMELINE_UNAVAILABLE"),
            ({**AFTER, "timeline_id": None}, "RIPPLE_TIMELINE_UNAVAILABLE"),
            ({**AFTER, "timeline_id": "invalid"}, "RIPPLE_TIMELINE_UNAVAILABLE"),
        ):
            with self.subTest(after=after), \
                    patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                        project, before, project, project, after, project])), \
                    patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                plan = await server.dispatch(self.plan_args())
                self.assertTrue(plan["timeline_identity_captured"])
                result = await server.dispatch({
                    "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
                self.assertEqual(result.get("error_code"), expected_error)
                self.assertEqual(result["passed"], expected_error is None)
                if expected_error is None:
                    self.assertTrue(result["timeline_identity_checked"])
                post.assert_not_awaited()

    async def test_explicitly_unavailable_timeline_cannot_be_captured(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                PROJECT, {**BEFORE, "timeline_id": None}, PROJECT])):
            plan = await server.dispatch(self.plan_args())
        self.assertEqual(plan["error_code"], "RIPPLE_TIMELINE_UNAVAILABLE")
        self.assertNotIn("plan_id", plan)

    async def test_inventory_identity_requires_matching_project_receipts(self):
        timeline_id = "timeline:" + "a" * 32
        project = {**PROJECT, "timeline_id": timeline_id}
        before = {**BEFORE, "timeline_id": timeline_id}
        after = {**AFTER, "timeline_id": timeline_id}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[PROJECT, before, PROJECT])):
            unavailable = await server.dispatch(self.plan_args())
        self.assertEqual(unavailable.get("error_code"), "RIPPLE_TIMELINE_UNAVAILABLE")
        self.assertNotIn("plan_id", unavailable)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                project, before, project, PROJECT, after, PROJECT])), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            plan = await server.dispatch(self.plan_args())
            verification = await server.dispatch({
                "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertFalse(verification["passed"])
        self.assertEqual(verification["error_code"], "RIPPLE_TIMELINE_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_project_switch_during_capture_fails_without_plan_handle(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          side_effect=[PROJECT, BEFORE, OTHER_PROJECT]) as get:
            result = await server.dispatch(self.plan_args())
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_CHANGED")
        self.assertFalse(result["success"])
        self.assertNotIn("plan_id", result)
        self.assertEqual(get.await_count, 3)

    async def test_same_path_timeline_switch_rejects_capture_and_verification(self):
        first_id = "timeline:" + "a" * 32
        second_id = "timeline:" + "b" * 32
        project = {**PROJECT, "timeline_id": first_id}
        switched = {**PROJECT, "timeline_id": second_id}
        before = {**BEFORE, "timeline_id": first_id}
        after = {**AFTER, "timeline_id": first_id}
        for receipt, inventory, expected in (
            (switched, before, "RIPPLE_TIMELINE_CHANGED"),
            (project, {**before, "timeline_id": second_id}, "RIPPLE_TIMELINE_CHANGED"),
            (PROJECT, before, "RIPPLE_TIMELINE_UNAVAILABLE"),
            ({**PROJECT, "timeline_id": None}, before, "RIPPLE_TIMELINE_UNAVAILABLE"),
            (project, BEFORE, "RIPPLE_TIMELINE_UNAVAILABLE"),
        ):
            with self.subTest(receipt=receipt, inventory=inventory):
                with patch.object(server, "ymm4_get", AsyncMock(
                        side_effect=[project, inventory, receipt])):
                    plan = await server.dispatch(self.plan_args())
                self.assertEqual(plan.get("error_code"), expected)
                self.assertNotIn("plan_id", plan)

        for receipts, expected in (
            ([project, after, project], None),
            ([switched, after, project], "RIPPLE_TIMELINE_CHANGED"),
            ([project, after, switched], "RIPPLE_TIMELINE_CHANGED"),
            ([project, AFTER, project], "RIPPLE_TIMELINE_UNAVAILABLE"),
        ):
            with self.subTest(receipts=receipts):
                with patch.object(server, "ymm4_get", AsyncMock(
                        side_effect=[project, before, project, *receipts])):
                    plan = await server.dispatch(self.plan_args())
                    self.assertTrue(plan["success"])
                    result = await server.dispatch({
                        "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
                self.assertEqual(result.get("error_code"), expected)
                self.assertEqual(result["passed"], expected is None)

    async def test_project_switch_after_capture_rejects_false_positive(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          side_effect=[PROJECT, BEFORE, PROJECT,
                                       OTHER_PROJECT]) as get:
            plan = await server.dispatch(self.plan_args())
            self.assertTrue(plan["success"])
            result = await server.dispatch({
                "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_CHANGED")
        self.assertFalse(result["passed"])
        self.assertEqual(get.await_count, 4)

    async def test_changed_or_unavailable_timeline_is_detected_before_inventory(self):
        identity = "timeline:" + "a" * 32
        project = {**PROJECT, "timeline_id": identity}
        before = {**BEFORE, "timeline_id": identity}
        for observed, expected in (
            ({**PROJECT, "timeline_id": "timeline:" + "b" * 32}, "RIPPLE_TIMELINE_CHANGED"),
            ({**PROJECT, "timeline_id": None}, "RIPPLE_TIMELINE_UNAVAILABLE"),
            (PROJECT, "RIPPLE_TIMELINE_UNAVAILABLE"),
        ):
            with self.subTest(observed=observed), patch.object(
                    server, "ymm4_get", AsyncMock(side_effect=[
                        project, before, project, observed,
                        httpx.ReadTimeout("the switched inventory never responds")])) as get:
                plan = await server.dispatch(self.plan_args())
                result = await server.dispatch({
                    "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
                self.assertEqual(result["error_code"], expected)
                self.assertFalse(result["passed"])
                self.assertEqual(get.await_count, 4)

    async def test_inconsistent_video_settings_stop_verification_before_inventory(self):
        project = {**PROJECT, "fps": 60, "width": 1920}
        for observed, expected, fields in (
            ({**project, "fps": 30}, "RIPPLE_PROJECT_SETTINGS_CHANGED", ["fps"]),
            ({**project, "width": None}, "RIPPLE_PROJECT_SETTINGS_CHANGED", ["width"]),
            ({**project, "height": 1080}, "RIPPLE_PROJECT_SETTINGS_CHANGED", ["height"]),
            ({**project, "fps": 60.0}, "RIPPLE_PROJECT_SETTINGS_UNAVAILABLE", None),
        ):
            with (self.subTest(observed=observed),
                  patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                      project, BEFORE, project, observed,
                      httpx.ReadTimeout("timeline inventory is unavailable")])) as get,
                  patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
                plan = await server.dispatch(self.plan_args())
                self.assertTrue(plan["success"])
                result = await server.dispatch(
                    {"action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
                self.assertEqual(result["error_code"], expected)
                self.assertEqual(result.get("mismatched_fields"), fields)
                self.assertFalse(result["passed"])
                self.assertEqual(get.await_count, 4)
                post.assert_not_awaited()

    async def test_posix_case_only_project_switch_is_detected_by_dispatch(self):
        original = {"success": True, "projectPath": "/home/editor/Movie.ymmp"}
        switched = {"success": True, "projectPath": "/home/editor/movie.ymmp"}
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          side_effect=[original, BEFORE, original,
                                       switched, AFTER, switched]):
            plan = await server.dispatch(self.plan_args())
            self.assertTrue(plan["success"])
            result = await server.dispatch({
                "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertFalse(result["passed"])
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_CHANGED")

    async def test_project_switch_during_verify_fails_closed(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          side_effect=[PROJECT, BEFORE, PROJECT,
                                       PROJECT, AFTER, OTHER_PROJECT]):
            plan = await server.dispatch(self.plan_args())
            result = await server.dispatch({
                "action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_CHANGED")
        self.assertFalse(result["passed"])

    async def test_unsaved_project_refuses_capture_before_inventory_read(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock,
                          return_value={"success": True, "projectPath": None}) as get:
            result = await server.dispatch(self.plan_args())
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_UNAVAILABLE")
        get.assert_awaited_once_with("/project")

    async def test_indeterminate_project_receipt_cannot_support_captured_evidence(self):
        uncertain = {**PROJECT, "outcome_unknown": True}
        with patch.object(server, "ymm4_get", AsyncMock(
                side_effect=[uncertain, BEFORE, PROJECT])):
            plan = await server.dispatch(self.plan_args())
        self.assertEqual(plan["error_code"], "RIPPLE_PROJECT_UNAVAILABLE")
        self.assertNotIn("plan_id", plan)

        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                PROJECT, BEFORE, PROJECT, PROJECT, AFTER, uncertain])):
            plan = await server.dispatch(self.plan_args())
            result = await server.dispatch({"action": "verify_ripple_delete", "plan_id": plan["plan_id"]})
        self.assertEqual(result["error_code"], "RIPPLE_PROJECT_UNAVAILABLE")
        self.assertFalse(result["passed"])

    async def test_invalid_capture_flag_rejected_before_host_read(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaises(ValueError):
                await server.dispatch({**self.plan_args(), "capture_evidence": "yes"})
            get.assert_not_awaited()


if __name__ == "__main__":
    unittest.main()
