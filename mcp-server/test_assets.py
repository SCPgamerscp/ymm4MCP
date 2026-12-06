"""Asset discovery dispatch validation without YMM4."""
import unittest
from unittest.mock import AsyncMock, patch

import server


class AssetDispatchTests(unittest.IsolatedAsyncioTestCase):
    async def test_unused_only_refuses_partial_or_uncertain_inventory(self):
        for items, code in (
                ({"count": 1, "items": []}, "ITEMS_INVENTORY_INCOMPLETE"),
                ({"count": 0, "items": [], "outcome_unknown": True}, "ITEMS_UNAVAILABLE"),
                ({"count": 1, "items": [None]}, "ITEMS_UNAVAILABLE"),
                ({"count": 1, "items": [{"type": "AudioItem", "source_path": "relative.wav"}]},
                 "ASSET_USAGE_UNVERIFIED")):
            with self.subTest(items=items), patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                    {"success": True, "assets": [{"path": "C:/Media/clip.wav"}]}, items])):
                result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                                "directory": "C:/Media", "include_usage": True,
                                                "unused_only": True})
            self.assertEqual(result["error_code"], code)
            self.assertNotIn("assets", result)

    async def test_unused_assets_are_not_certified_for_duplicate_item_ids(self):
        scan = {"success": True, "assets": [{"path": "C:/Media/spare.mp4"}]}
        inventory = {"count": 2, "items": [
            {"item_id": "duplicate", "type": "VideoItem", "source_path": "C:/Media/used.mp4"},
            {"item_id": "duplicate", "type": "ImageItem", "source_path": "C:/Media/image.png"},
        ]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[scan, inventory])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True,
                                            "unused_only": True})
        self.assertFalse(result["success"])
        self.assertEqual(result["error_code"], "ITEM_ID_AMBIGUOUS")
        self.assertNotIn("assets", result)

    async def test_usage_keeps_posix_paths_case_sensitive(self):
        scan = {"success": True, "assets": [{"path": "/media/Clip.mp4"}, {"path": "/media/clip.mp4"}]}
        items = {"count": 1, "items": [{"item_id": "native:1", "source_path": "/media/Clip.mp4"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[scan, items])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "/media", "include_usage": True})
        self.assertEqual([asset["in_use"] for asset in result["assets"]], [True, False])

    async def test_usage_joins_host_paths_case_insensitively(self):
        scan = {"success": True, "assets": [{"path": "C:/Media/clip.mp4"},
                                             {"path": "C:/Media/unused.wav"}]}
        items = {"items": [{"item_id": "native:1", "source_path": "c:\\media\\CLIP.mp4"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[scan, items])) as get:
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True})
        self.assertEqual(get.await_count, 2)
        self.assertEqual(result["assets"][0]["used_by_item_ids"], ["native:1"])
        self.assertFalse(result["assets"][1]["in_use"])

    async def test_usage_does_not_claim_unused_when_items_unavailable(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"success": True, "assets": []}, {"error": "unavailable"}])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True})
        self.assertEqual(result["error_code"], "ITEMS_UNAVAILABLE")

    async def test_unknown_media_source_does_not_claim_asset_unused(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"success": True, "assets": [{"path": "C:/Media/clip.mp4"}]},
                {"items": [{"item_id": "native:1", "type": "VideoItem"}]}])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True})
        self.assertIsNone(result["assets"][0]["in_use"])
        self.assertFalse(result["usage_complete"])

    async def test_unused_only_filters_verified_scan(self):
        scan = {"success": True, "assets": [{"path": "C:/Media/used.mp4"},
                                             {"path": "C:/Media/spare.wav"}], "truncated": False}
        items = {"items": [{"item_id": "native:1", "type": "VideoItem",
                            "source_path": "c:\\media\\used.mp4"}]}
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[scan, items])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True,
                                            "unused_only": True})
        self.assertEqual([asset["path"] for asset in result["assets"]], ["C:/Media/spare.wav"])
        self.assertTrue(result["usage_complete"])
        self.assertFalse(result["truncated"])

    async def test_unused_only_refuses_unknown_media_path(self):
        with patch.object(server, "ymm4_get", AsyncMock(side_effect=[
                {"success": True, "assets": [{"path": "C:/Media/spare.wav"}]},
                {"items": [{"type": "AudioItem"}]}])):
            result = await server.dispatch({"action": "get_info", "sub_action": "assets",
                                            "directory": "C:/Media", "include_usage": True,
                                            "unused_only": True})
        self.assertEqual(result["error_code"], "ASSET_USAGE_UNVERIFIED")

    async def test_missing_item_type_leaves_unmatched_asset_usage_unknown(self):
        for fields in ({}, {"type": None}, {"type": "Other..VideoItem"}, {"type": False}):
            for unused_only in (True, False):
                with self.subTest(fields=fields, unused_only=unused_only):
                    scan = {"success": True, "assets": [
                        {"path": "C:/Media/used.mp4"}, {"path": "C:/Media/maybe-used.mp4"}]}
                    items = {"count": 2, "items": [
                        {"item_id": "native:used", "source_path": "C:/Media/used.mp4"},
                        {"item_id": "native:unknown", **fields},
                    ]}
                    with patch.object(server, "ymm4_get", AsyncMock(side_effect=[scan, items])):
                        result = await server.dispatch({
                            "action": "get_info", "sub_action": "assets", "directory": "C:/Media",
                            "include_usage": True, "unused_only": unused_only})
                    if unused_only:
                        self.assertEqual(result["error_code"], "ASSET_USAGE_UNVERIFIED")
                    else:
                        self.assertFalse(result["usage_complete"])
                        self.assertEqual([asset["in_use"] for asset in result["assets"]], [True, None])

    async def test_unused_only_requires_usage_before_host_call(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            with self.assertRaises(ValueError):
                await server.dispatch({"action": "get_info", "sub_action": "assets",
                                       "directory": "C:/Media", "unused_only": True})
            get.assert_not_awaited()

    async def test_encoded_query_and_options(self):
        with patch.object(server, "ymm4_get", AsyncMock(return_value={"success": True})) as get:
            await server.dispatch({"action": "get_info", "sub_action": "assets",
                                   "directory": "C:/素材/効果音", "query": "爆発&SE",
                                   "recursive": True, "hash": True, "max_results": 20})
            get.assert_awaited_once_with("/media/assets?directory=C%3A%2F%E7%B4%A0%E6%9D%90%2F%E5%8A%B9%E6%9E%9C%E9%9F%B3&query=%E7%88%86%E7%99%BA%26SE&recursive=true&hash=true&max_results=20")

    async def test_invalid_options_do_not_call_ymm4(self):
        with patch.object(server, "ymm4_get", new_callable=AsyncMock) as get:
            for args in ({"directory": "relative"}, {"directory": "C:/media", "hash": "true"},
                         {"directory": "C:/media", "max_results": 0},
                         {"directory": "C:/media", "recursive": 1}):
                with self.subTest(args=args), self.assertRaises(ValueError):
                    await server.dispatch({"action": "get_info", "sub_action": "assets", **args})
            get.assert_not_awaited()
