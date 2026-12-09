"""MCP integration regression for the read-only ripple planner (#61)."""
import unittest
from unittest.mock import AsyncMock, patch

import server


class RippleDispatchTests(unittest.IsolatedAsyncioTestCase):
    async def test_live_preflight_requires_an_explicit_inventory_count(self):
        item = {"item_id": "native:cut", "frame": 10, "length": 10,
                "layer": 1, "revision": "r1"}
        for items, count, valid in (([], {}, False), ([item], {}, False),
                                    ([item], {"count": True}, False),
                                    ([item], {"count": 2}, False),
                                    ([], {"count": 0}, True), ([item], {"count": 1}, True)):
            with self.subTest(items=items, count=count), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value={"items": items, **count})) as get, \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({
                    "action": "plan_ripple_delete", "start_frame": 10, "end_frame": 20,
                    "expected_revisions": {"native:cut": "r1"} if items else {}})
                self.assertEqual(result["success"], valid)
                if not valid:
                    self.assertEqual(result["error_code"], "RIPPLE_SNAPSHOT_UNAVAILABLE")
                    self.assertNotIn("operations", result)
                get.assert_awaited_once_with("/items")
                post.assert_not_awaited()

    async def test_live_preflight_rejects_an_unconfirmed_active_timeline(self):
        snapshot = {"success": True, "count": 1, "items": [
            {"item_id": "native:cut", "frame": 10, "length": 10,
             "layer": 1, "revision": "r1"}]}
        for identity, valid in (({"timeline_id": None}, False), ({"timeline_id": "invalid"}, False),
                                ({"timeline_id": "timeline:" + "a" * 32}, True), ({}, True)):
            with self.subTest(identity=identity), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value={**snapshot, **identity})) as get, \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({
                    "action": "plan_ripple_delete", "start_frame": 10, "end_frame": 20,
                    "expected_revisions": {"native:cut": "r1"}})

                self.assertEqual(result["success"], valid, result)
                self.assertFalse(result["executable"])
                if valid:
                    self.assertEqual(result["delete_count"], 1)
                else:
                    self.assertEqual(result["error_code"], "RIPPLE_TIMELINE_UNAVAILABLE")
                    self.assertNotIn("operations", result)
                get.assert_awaited_once_with("/items")
                post.assert_not_awaited()

    async def test_caller_snapshot_with_a_different_timeline_id_does_not_pass(self):
        before = {"count": 1, "items": [
            {"item_id": "after", "frame": 20, "length": 10, "layer": 1, "revision": "r1"}],
            "timeline_id": "timeline:" + "a" * 32}
        after = {"count": 1, "items": [{**before["items"][0], "frame": 10, "revision": "r2"}],
                 "timeline_id": "timeline:" + "b" * 32}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=after)):
            result = await server.dispatch({
                "action": "verify_ripple_delete", "before_snapshot": before,
                "start_frame": 10, "end_frame": 20, "expected_revisions": {"after": "r1"}})
        self.assertFalse(result["passed"])
        self.assertEqual(result["error_code"], "RIPPLE_TIMELINE_CHANGED")

    async def test_indeterminate_item_snapshot_cannot_authorize_ripple_plan_or_verification(self):
        snapshot = {"success": True, "count": 0, "items": []}
        cut = {"start_frame": 10, "end_frame": 20}
        for unknown in (True, 0, None):
            uncertain = {**snapshot, "outcome_unknown": unknown}
            with self.subTest(unknown=unknown):
                with patch.object(server, "ymm4_get", AsyncMock(return_value=uncertain)):
                    plan = await server.dispatch({"action": "plan_ripple_delete", **cut})
                    after = await server.dispatch({
                        "action": "verify_ripple_delete", "before_snapshot": snapshot, **cut})
                with patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)):
                    before = await server.dispatch({
                        "action": "verify_ripple_delete", "before_snapshot": uncertain, **cut})
                self.assertEqual(plan["error_code"], "RIPPLE_SNAPSHOT_UNAVAILABLE")
                self.assertNotIn("operations", plan)
                self.assertEqual(before["error_code"], "RIPPLE_BEFORE_SNAPSHOT_INVALID")
                self.assertEqual(after["error_code"], "RIPPLE_AFTER_SNAPSHOT_INVALID")

    async def test_dispatch_only_reads_live_items(self):
        snapshot = {"success": True, "count": 2, "items": [
            {"item_id": "native:cut", "frame": 10, "length": 10,
             "layer": 1, "revision": "r1"},
            {"item_id": "native:after", "frame": 20, "length": 10,
             "layer": 1, "revision": "r2"}]}
        with (patch.object(server, "ymm4_get", new_callable=AsyncMock, return_value=snapshot) as get,
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "plan_ripple_delete", "start_frame": 10, "end_frame": 20,
                "layers": [1],
                "expected_revisions": {"native:cut": "r1", "native:after": "r2"}})
        self.assertTrue(result["success"])
        self.assertFalse(result["executable"])
        self.assertEqual(result["delete_count"], 1)
        self.assertEqual(result["move_count"], 1)
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_invalid_range_fails_before_host_read(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "plan_ripple_delete",
                                       "start_frame": 20, "end_frame": 10})
            get.assert_not_awaited()

    async def test_stale_revision_fails_without_post(self):
        snapshot = {"count": 1, "items": [{"item_id": "native:a", "frame": 30,
                               "length": 10, "layer": 1, "revision": "new"}]}
        with (patch.object(server, "ymm4_get", new_callable=AsyncMock, return_value=snapshot),
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "plan_ripple_delete", "start_frame": 10, "end_frame": 20,
                "expected_revisions": {"native:a": "old"}})
        self.assertEqual(result["error_code"], "RIPPLE_CONFLICT")
        post.assert_not_awaited()


    async def test_verify_ripple_delete_reads_only_current_snapshot(self):
        before = {"success": True, "count": 2, "items": [
            {"item_id": "cut", "frame": 10, "length": 10, "layer": 1, "revision": "r1"},
            {"item_id": "after", "frame": 20, "length": 10, "layer": 1, "revision": "r2"}]}
        after = {"success": True, "count": 1, "items": [
            {"item_id": "after", "frame": 10, "length": 10, "layer": 1, "revision": "r3"}]}
        with (patch.object(server, "ymm4_get", new_callable=AsyncMock, return_value=after) as get,
              patch.object(server, "ymm4_post", new_callable=AsyncMock) as post):
            result = await server.dispatch({
                "action": "verify_ripple_delete", "before_snapshot": before,
                "start_frame": 10, "end_frame": 20, "layers": [1],
                "expected_revisions": {"cut": "r1", "after": "r2"}})
        self.assertTrue(result["passed"])
        self.assertFalse(result["atomicity_verified"])
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_verify_ripple_delete_detects_missing_shift(self):
        before = {"count": 1, "items": [
            {"item_id": "after", "frame": 20, "length": 10, "layer": 1, "revision": "r1"}]}
        with patch.object(server, "ymm4_get", new_callable=AsyncMock, return_value=before):
            result = await server.dispatch({
                "action": "verify_ripple_delete", "before_snapshot": before,
                "start_frame": 10, "end_frame": 20,
                "expected_revisions": {"after": "r1"}})
        self.assertFalse(result["passed"])
        self.assertEqual(result["issues"][0]["code"], "RIPPLE_FIELD_MISMATCH")

    async def test_verifying_removal_of_last_item_requires_a_readable_inventory(self):
        before = {"count": 1, "items": [
            {"item_id": "cut", "frame": 10, "length": 10, "layer": 1, "revision": "r1"}]}
        args = {"action": "verify_ripple_delete", "before_snapshot": before,
                "start_frame": 10, "end_frame": 20, "expected_revisions": {"cut": "r1"}}
        outcomes = ({"success": False, "error_code": "ITEMS_UNAVAILABLE"},
                    {"count": 0, "items": []})
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=outcomes)):
            unavailable = await server.dispatch(args)
            empty = await server.dispatch(args)
        self.assertFalse(unavailable["passed"])
        self.assertEqual(unavailable["error_code"], "RIPPLE_AFTER_SNAPSHOT_INVALID")
        self.assertTrue(empty["passed"])

    async def test_verify_ripple_delete_requires_before_snapshot(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "verify_ripple_delete",
                                       "start_frame": 10, "end_frame": 20})
            get.assert_not_awaited()



if __name__ == "__main__":
    unittest.main()
