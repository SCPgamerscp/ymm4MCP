"""Explicit expression presets must target one current FaceItem without guessing."""
import unittest
from unittest.mock import AsyncMock, patch

import httpx

import server


ARGS = {"action": "set_expression", "item_id": "native:face", "expression": "angry",
        "expression_map": {"angry": "C:/faces/angry.png"}}
TIMELINE = "timeline:" + "a" * 32
ITEMS = {"success": True, "timeline_id": TIMELINE, "items": [{"item_id": "native:face", "type": "FaceItem",
                                     "revision": "r1"}]}
LEGACY_ITEMS = {key: value for key, value in ITEMS.items() if key != "timeline_id"}
VERIFIED = {"success": True, "item_id": "native:face", "changed": True, "revision": "r2",
            "face_path": "C:/faces/angry.png", "results": ["FacePath=OK"],
            "error_code": None, "outcome_unknown": False, "timeline_id": TIMELINE}


class ExpressionTests(unittest.IsolatedAsyncioTestCase):
    async def test_dry_run_resolves_preset_without_mutation(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)) as get, \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch(ARGS)
        self.assertTrue(result["dry_run"])
        self.assertEqual(result["face_path"], "C:/faces/angry.png")
        get.assert_awaited_once_with("/items")
        post.assert_not_awaited()

    async def test_legacy_inventory_can_preview_but_cannot_write(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=LEGACY_ITEMS)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=VERIFIED)) as post:
            preview = await server.dispatch(ARGS)
            self.assertTrue(preview["dry_run"])
            self.assertNotIn("timeline_id", preview)
            result = await server.dispatch({**ARGS, "dry_run": False,
                                            "expected_revision": preview["revision"]})
        self.assertFalse(result["success"], result)
        self.assertEqual(result["error_code"], "FACE_TIMELINE_UNAVAILABLE")
        post.assert_not_awaited()

    async def test_unavailable_face_revision_never_authorizes_an_expression(self):
        items = {**ITEMS, "items": [{**ITEMS["items"][0], "revision": ""}]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=items)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            for dry_run in (True, False):
                result = await server.dispatch({**ARGS, "dry_run": dry_run})
                self.assertEqual(result["error_code"], "FACE_REVISION_UNAVAILABLE")
            post.assert_not_awaited()

    async def test_apply_uses_current_revision(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=VERIFIED)) as post:
            result = await server.dispatch({**ARGS, "dry_run": False, "expected_revision": "r1"})
        self.assertTrue(result["success"])
        self.assertTrue(result["verified"])
        self.assertEqual(result["revision"], "r2")
        post.assert_awaited_once_with("/items/face/param", {
            "item_id": "native:face", "expected_revision": "r1", "FacePath": "C:/faces/angry.png",
            "require_face_path_readback": True, "expected_timeline_id": TIMELINE})

    async def test_expression_write_is_bound_to_the_timeline_from_inventory(self):
        timeline_id = "timeline:" + "a" * 32
        items = {**ITEMS, "count": 1, "timeline_id": timeline_id}
        rejected = {"success": False, "changed": False, "outcome_unknown": False,
                    "error_code": "FACE_TIMELINE_CHANGED"}

        async def apply(path, body, **kwargs):
            # A second timeline with the same item ID and revision is
            # active on the host when this queued request is handled.
            if body.get("expected_timeline_id") == timeline_id:
                return rejected
            return VERIFIED

        with (
            patch.object(server, "ymm4_get", AsyncMock(return_value=items)),
            patch.object(server, "ymm4_post", AsyncMock(side_effect=apply)) as post,
        ):
            result = await server.dispatch({**ARGS, "dry_run": False})
        self.assertFalse(result["success"])
        self.assertEqual(result["details"]["error_code"], "FACE_TIMELINE_CHANGED")
        post.assert_awaited_once()

    async def test_expression_apply_uses_the_reviewed_timeline_identity(self):
        reviewed = "timeline:" + "a" * 32
        with patch.object(server, "ymm4_get", AsyncMock(return_value={**ITEMS, "timeline_id": reviewed})):
            preview = await server.dispatch(ARGS)
        self.assertEqual(preview.get("timeline_id"), reviewed)

        options = {**ARGS, "dry_run": False, "expected_revision": preview["revision"],
                   "expected_timeline_id": reviewed}
        for snapshot, code in (
            ({**ITEMS, "timeline_id": "timeline:" + "b" * 32}, "FACE_TIMELINE_CHANGED"),
            (LEGACY_ITEMS, "FACE_TIMELINE_UNAVAILABLE"),
        ):
            with self.subTest(code=code), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=VERIFIED)) as post:
                result = await server.dispatch(options)
            self.assertEqual(result["error_code"], code)
            post.assert_not_awaited()

        with patch.object(server, "ymm4_get", AsyncMock(return_value={**ITEMS, "timeline_id": reviewed})), \
             patch.object(server, "ymm4_post", AsyncMock(return_value={**VERIFIED, "timeline_id": reviewed})) as post:
            result = await server.dispatch(options)
        self.assertTrue(result["verified"])
        self.assertEqual(post.await_args.args[1]["expected_timeline_id"], reviewed)

    async def test_apply_requires_the_same_timeline_in_the_mutation_readback(self):
        timeline_id = "timeline:" + "a" * 32
        items = {**ITEMS, "timeline_id": timeline_id}
        missing_timeline = {key: value for key, value in VERIFIED.items() if key != "timeline_id"}
        for receipt in (missing_timeline, {**VERIFIED, "timeline_id": "timeline:" + "b" * 32},
                        {"success": False, "error_code": "FACE_TIMELINE_CHANGED",
                         "changed": True, "outcome_unknown": True}):
            with self.subTest(receipt=receipt), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=items)), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=receipt)) as post:
                result = await server.dispatch({**ARGS, "dry_run": False})
            self.assertEqual(result["error_code"], "EXPRESSION_OUTCOME_UNKNOWN")
            self.assertTrue(result["outcome_unknown"])
            self.assertNotIn("verified", result)
            post.assert_awaited_once()

    async def test_invalid_expected_expression_timeline_rejects_host_access(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaisesRegex(ValueError, "expected_timeline_id"):
                await server.dispatch({**ARGS, "expected_timeline_id": 52})
        get.assert_not_awaited()

    async def test_unidentified_live_timeline_stops_before_expression_write(self):
        for invalid in (None, "", "garbled"):
            with self.subTest(timeline_id=invalid):
                items = {**ITEMS, "count": 1, "timeline_id": invalid}
                with (
                    patch.object(server, "ymm4_get", AsyncMock(return_value=items)),
                    patch.object(server, "ymm4_post", AsyncMock(return_value=VERIFIED)) as post,
                ):
                    result = await server.dispatch({**ARGS, "dry_run": False})
                post.assert_not_awaited()
                self.assertEqual(result["error_code"], "FACE_TIMELINE_UNAVAILABLE")

    async def test_unverified_write_cannot_certify_expression_change(self):
        replies = [
            {"success": True, "revision": "r2"},
            {**VERIFIED, "item_id": "native:other"},
            {**VERIFIED, "revision": "r1"},
            {**VERIFIED, "revision": "  "},
            {**VERIFIED, "face_path": "C:/faces/happy.png"},
            {**VERIFIED, "results": ["FacePath=NG"]},
            {**VERIFIED, "error_code": "FACE_PARAM_UNVERIFIED"},
            {**VERIFIED, "changed": False},
            {"success": False, "outcome_unknown": True, "error_code": "FACE_PARAM_UNVERIFIED"},
            {"success": False},
            {"success": False, "changed": 1, "error_code": "FACE_PARAM_INVALID"},
            {"success": False, "changed": None, "error_code": "FACE_PARAM_INVALID"},
        ]
        for reply in replies:
            with self.subTest(reply=reply), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=reply)) as post:
                result = await server.dispatch({**ARGS, "dry_run": False})
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "EXPRESSION_OUTCOME_UNKNOWN")
                self.assertTrue(result["outcome_unknown"])
                self.assertNotIn("verified", result)
                post.assert_awaited_once()

    async def test_unreadable_http_receipt_reports_unknown_outcome_without_retry(self):
        base = "http://127.0.0.1:9876/api"
        url = f"{base}/items/face/param"
        for body in (b'{"success":', b'\xff{"success":true}'):
            reply = httpx.Response(200, content=body, request=httpx.Request("POST", url))
            with self.subTest(body=body), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)), \
                 patch.object(server, "connection_settings", return_value=(base, {})), \
                 patch.object(server, "_get_http_client") as client:
                client.return_value.post = AsyncMock(return_value=reply)
                result = await server.dispatch({**ARGS, "dry_run": False})
                client.return_value.post.assert_awaited_once()
                self.assertFalse(result["success"])
                self.assertEqual(result["error_code"], "EXPRESSION_OUTCOME_UNKNOWN")
                self.assertEqual(result["item_id"], "native:face")
                self.assertTrue(result["outcome_unknown"])
                self.assertNotIn("verified", result)

    async def test_native_tachie_face_can_preview_and_apply_an_expression(self):
        for native_type in ("TachieFaceItem", "YukkuriMovieMaker.Project.Items.TachieFaceItem"):
            items = {**ITEMS, "items": [{**ITEMS["items"][0], "type": native_type}]}
            with self.subTest(native_type=native_type), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=items)), \
                 patch.object(server, "ymm4_post", AsyncMock(return_value=VERIFIED)) as post:
                preview = await server.dispatch(ARGS)
                self.assertTrue(preview["dry_run"])
                post.assert_not_awaited()
                result = await server.dispatch({**ARGS, "dry_run": False,
                                                "expected_revision": preview["revision"]})
                self.assertTrue(result["verified"])
                post.assert_awaited_once()

    async def test_preflight_rejection_on_older_plugin_is_reported_as_failed(self):
        reply = {"success": False, "changed": False, "error_code": "FACE_PARAM_INVALID",
                 "results": ["require_face_path_readback=NOTFOUND"]}
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)), \
             patch.object(server, "ymm4_post", AsyncMock(return_value=reply)):
            result = await server.dispatch({**ARGS, "dry_run": False})
        self.assertEqual(result["error_code"], "EXPRESSION_UPDATE_FAILED")
        self.assertNotIn("outcome_unknown", result)

    async def test_invalid_inventory_and_foreign_type_never_mutate(self):
        other = {"items": [{**ITEMS["items"][0], "type": "Unrelated.NotFaceItem"}]}
        for snapshot, code in ((other, "FACE_ITEM_NOT_FOUND"),
                               ({**ITEMS, "count": 2}, "ITEMS_INVENTORY_INCOMPLETE"),
                               ({**ITEMS, "outcome_unknown": True}, "ITEMS_UNAVAILABLE"),
                               ({**ITEMS, "error_code": "UNAVAILABLE"}, "ITEMS_UNAVAILABLE")):
            with self.subTest(snapshot=snapshot), \
                 patch.object(server, "ymm4_get", AsyncMock(return_value=snapshot)), \
                 patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
                result = await server.dispatch({**ARGS, "dry_run": False})
            self.assertEqual(result["error_code"], code)
            post.assert_not_awaited()

    async def test_stale_revision_and_invalid_mapping_never_mutate(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value=ITEMS)), \
             patch.object(server, "ymm4_post", new_callable=AsyncMock) as post:
            result = await server.dispatch({**ARGS, "dry_run": False, "expected_revision": "old"})
            self.assertEqual(result["error_code"], "REVISION_CONFLICT")
            with self.assertRaises(ValueError):
                await server.dispatch({**ARGS, "expression_map": {"happy": "unused"}})
            post.assert_not_awaited()
